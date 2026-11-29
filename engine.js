/* MemSim engine: approximately-timed model of an MRAM memory subsystem with an
   SRAM "Turbo Engine" cache. Pure JS, no DOM. All parameters are ESTIMATES. */
(function (root) {
  "use strict";

  function mulberry32(seed) {
    return function () {
      seed |= 0; seed = (seed + 0x6D2B79F5) | 0;
      let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
  }

  // ---------------- configurations (estimated parameters) ----------------
  const PARAMS = [
    // key, label, unit, group, basis
    ["clockGHz", "Controller clock", "GHz", "Timing", "Typical 22nm/28nm low-power SoC clock"],
    ["cacheKB", "Turbo Engine (SRAM cache) size", "KB", "Turbo Engine", "Design choice"],
    ["ways", "Cache associativity", "ways", "Turbo Engine", "Design choice"],
    ["cacheHit", "Cache hit latency", "cycles", "Turbo Engine", "Small SRAM array, 1–3 cycles"],
    ["banks", "MRAM banks", "banks", "MRAM", "Design choice; 8–32 typical"],
    ["rowB", "MRAM row (page) buffer", "bytes", "MRAM", "Design choice"],
    ["mramRead", "MRAM read latency", "cycles", "MRAM", "eMRAM macro reads ~5–10 ns (public foundry data)"],
    ["mramRowHit", "MRAM row-buffer hit latency", "cycles", "MRAM", "Estimate: sense-amp latch reuse"],
    ["mramWrite", "MRAM write latency", "cycles", "MRAM", "STT write pulse ~20–50 ns (literature range)"],
    ["mshr", "Outstanding misses (MSHRs)", "entries", "Controller", "Design choice"],
    ["wbuf", "Write buffer depth", "entries", "Controller", "Design choice"],
    ["inq", "Request queue depth", "entries", "Controller", "Design choice"],
    ["eSramRd", "SRAM read energy", "pJ/bit", "Energy", "Estimate for 22nm HD SRAM"],
    ["eSramWr", "SRAM write energy", "pJ/bit", "Energy", "Estimate for 22nm HD SRAM"],
    ["eMramRd", "MRAM read energy", "pJ/bit", "Energy", "Estimate; read energy close to SRAM-class"],
    ["eMramWr", "MRAM write energy", "pJ/bit", "Energy", "Estimate within the ~1–5 pJ/bit range"],
    ["eLogic", "Controller energy per request", "pJ", "Energy", "Estimate for control logic"],
    ["sramLeak", "SRAM leakage", "µW/KB", "Leakage", "Estimate; ULL process lowers leakage"],
    ["mramStandby", "MRAM periphery standby", "mW", "Leakage", "Array itself is non-volatile; periphery only"],
  ];

  const PRESETS = [
    { id: "eMRAM22", name: "22nm eMRAM · 256 KB Turbo Engine", node: "22nm", preset: true,
      clockGHz: 1.0, cacheKB: 256, ways: 8, cacheHit: 2, banks: 16, rowB: 1024,
      mramRead: 10, mramRowHit: 4, mramWrite: 30, mshr: 16, wbuf: 32, inq: 64,
      eSramRd: 0.05, eSramWr: 0.06, eMramRd: 0.25, eMramWr: 1.5, eLogic: 2.0,
      sramLeak: 15, mramStandby: 0.5 },
    { id: "eMRAM28", name: "28nm eMRAM · 256 KB Turbo Engine", node: "28nm", preset: true,
      clockGHz: 0.8, cacheKB: 256, ways: 8, cacheHit: 2, banks: 16, rowB: 1024,
      mramRead: 12, mramRowHit: 5, mramWrite: 36, mshr: 16, wbuf: 32, inq: 64,
      eSramRd: 0.07, eSramWr: 0.08, eMramRd: 0.35, eMramWr: 2.5, eLogic: 2.8,
      sramLeak: 26, mramStandby: 0.8 },
    { id: "eMRAM22s", name: "22nm eMRAM · 64 KB Turbo Engine", node: "22nm", preset: true,
      clockGHz: 1.0, cacheKB: 64, ways: 8, cacheHit: 2, banks: 16, rowB: 1024,
      mramRead: 10, mramRowHit: 4, mramWrite: 30, mshr: 16, wbuf: 32, inq: 64,
      eSramRd: 0.05, eSramWr: 0.06, eMramRd: 0.25, eMramWr: 1.5, eLogic: 2.0,
      sramLeak: 15, mramStandby: 0.5 },
  ];

  // ---------------- synthetic workloads ----------------
  const KB = 1024, MB = 1024 * 1024;
  const WORKLOADS = [
    { id: "kws", name: "Keyword spotting (model fits in cache)", rate: 0.5,
      desc: "180 KB of weights read in a loop plus a 32 KB activation buffer. After warm-up almost everything hits the Turbo Engine.",
      make(rng) {
        let w = 0; const W = 180 * KB, A = 32 * KB, base = 64 * MB;
        return () => {
          if (rng() < 0.7) { const a = w; w = (w + 64) % W; return [0, a]; }
          return [rng() < 0.4 ? 1 : 0, base + Math.floor(rng() * A / 64) * 64];
        };
      } },
    { id: "cnn", name: "Vision CNN inference (6 MB weights)", rate: 0.6,
      desc: "Weights stream sequentially from MRAM (cache misses, but row-buffer friendly); activations reuse a 192 KB working set.",
      make(rng) {
        let w = 0; const W = 6 * MB, A = 192 * KB, base = 64 * MB;
        return () => {
          if (rng() < 0.55) { const a = w; w = (w + 64) % W; return [0, a]; }
          return [rng() < 0.4 ? 1 : 0, base + Math.floor(rng() * A / 64) * 64];
        };
      } },
    { id: "llm", name: "Small transformer decode (24 MB weights + KV cache)", rate: 0.7,
      desc: "Weight streaming plus KV-cache appends (writes) and reads over the most recent 2 MB of context.",
      make(rng) {
        let w = 0, kv = 0; const W = 24 * MB, base = 128 * MB, KV = 16 * MB, win = 2 * MB;
        return () => {
          const r = rng();
          if (r < 0.6) { const a = w; w = (w + 64) % W; return [0, a]; }
          if (r < 0.7) { const a = base + kv; kv = (kv + 64) % KV; return [1, a]; }
          const back = Math.floor(rng() * Math.min(win, Math.max(kv, 64)) / 64) * 64;
          return [0, base + ((kv - back + KV) % KV)];
        };
      } },
    { id: "rand", name: "Random-access stress (64 MB)", rate: 0.5,
      desc: "Uniform random 64-byte accesses over 64 MB, 30% writes. Worst case for both cache and row buffer.",
      make(rng) {
        return () => [rng() < 0.3 ? 1 : 0, Math.floor(rng() * (64 * MB / 64)) * 64];
      } },
  ];

  function parseTrace(text) {
    const ops = [], addrs = [];
    for (const raw of text.split(/\r?\n/)) {
      const line = raw.trim();
      if (!line || line[0] === "#") continue;
      const parts = line.split(/[\s,;]+/);
      if (parts.length < 2) continue;
      const op = parts[0].toUpperCase();
      if (op !== "R" && op !== "W") continue;
      const a = parts[1].toLowerCase().startsWith("0x") ? parseInt(parts[1], 16) : parseInt(parts[1], 10);
      if (!Number.isFinite(a) || a < 0) continue;
      ops.push(op === "W" ? 1 : 0); addrs.push(Math.floor(a / 64) * 64);
    }
    return { ops, addrs };
  }

  function traceWorkload(name, trace) {
    return { id: "trace", name, rate: 0.5, desc: `Uploaded trace with ${trace.ops.length.toLocaleString()} accesses, replayed in a loop.`,
      make() { let i = 0; const n = trace.ops.length; return () => { const k = i; i = (i + 1) % n; return [trace.ops[k], trace.addrs[k]]; }; } };
  }

  // ---------------- simulator ----------------
  function Sim(cfg, workload, opts) {
    const o = Object.assign({ cycles: 2e6, window: 10000, rate: workload.rate, seed: 7 }, opts || {});
    const rng = mulberry32(o.seed);
    const gen = workload.make(mulberry32(o.seed + 101));
    const line = 64, bitsPerLine = line * 8;
    const nsPerCycle = 1 / cfg.clockGHz;
    const sets = Math.max(1, Math.floor(cfg.cacheKB * 1024 / line / cfg.ways));
    const tags = new Float64Array(sets * cfg.ways).fill(-1);
    const dirty = new Uint8Array(sets * cfg.ways);
    const lru = new Float64Array(sets * cfg.ways);
    const bankFree = new Float64Array(cfg.banks);
    const openRow = new Float64Array(cfg.banks).fill(-1);
    const linesPerRow = Math.max(1, cfg.rowB / line);
    // ring buffers
    const qA = new Float64Array(cfg.inq), qW = new Uint8Array(cfg.inq), qT = new Float64Array(cfg.inq);
    let qh = 0, ql = 0;
    const wA = new Float64Array(cfg.wbuf); let wh = 0, wl = 0;
    const mshr = [];

    const s = this;
    s.cfg = cfg; s.workload = workload; s.opts = o; s.t = 0; s.done = false;
    const tot = s.totals = {
      readHits: 0, readMisses: 0, writeHits: 0, writeMisses: 0, transactions: 0,
      bankReads: 0, bankWrites: 0, rowHits: 0, bankConflicts: 0, bankBusyCycles: 0,
      stallMshr: 0, stallWbuf: 0, issueBlocked: 0,
      qSum: 0, qMax: 0, wbSum: 0, wbMax: 0, mshrMax: 0,
      latSumR: 0, latMaxR: 0, latN: 0, bytes: 0,
      eSram: 0, eMram: 0, eLogic: 0, eLeakSram: 0, eLeakMram: 0,
    };
    const hist = new Uint32Array(2001); // read latency histogram, 1 ns buckets up to 2000 ns
    const series = s.series = { cycle: [], latency: [], bandwidth: [], readHits: [], readMisses: [], pTurbo: [], pMem: [], qIn: [], qWb: [] };
    let win = newWin();
    function newWin() { return { lat: 0, latN: 0, bytes: 0, eS: 0, eM: 0, eL: 0, q: 0, wb: 0, active: 0 }; }

    const leakSramPerCycle = cfg.sramLeak * cfg.cacheKB / 1000 * nsPerCycle; // mW*ns = pJ
    const leakMramPerCycle = cfg.mramStandby * nsPerCycle;

    function lookup(lineAddr) {
      const set = lineAddr % sets, base = set * cfg.ways;
      for (let i = 0; i < cfg.ways; i++) if (tags[base + i] === lineAddr) return base + i;
      return -1;
    }
    function victim(lineAddr) {
      const set = lineAddr % sets, base = set * cfg.ways;
      let v = base, best = Infinity;
      for (let i = 0; i < cfg.ways; i++) {
        const k = base + i;
        if (tags[k] === -1) return k;
        if (lru[k] < best) { best = lru[k]; v = k; }
      }
      return v;
    }
    function bankOf(lineAddr) { return lineAddr % cfg.banks; }
    function rowOf(lineAddr) { return Math.floor(lineAddr / cfg.banks / linesPerRow); }

    function sample() {
      const W = o.window, ns = W * nsPerCycle;
      series.cycle.push(s.t);
      series.latency.push(win.latN ? win.lat / win.latN * nsPerCycle : (series.latency.length ? series.latency[series.latency.length - 1] : 0));
      series.bandwidth.push(win.bytes / ns);
      series.readHits.push(tot.readHits);
      series.readMisses.push(tot.readMisses);
      series.pTurbo.push((win.eS + win.eL) / ns + cfg.sramLeak * cfg.cacheKB / 1000);
      series.pMem.push(win.eM / ns + cfg.mramStandby);
      series.qIn.push(win.q / W);
      series.qWb.push(win.wb / W);
      win = newWin();
    }

    s.step = function (n) {
      const end = Math.min(o.cycles, s.t + n);
      while (s.t < end) {
        const t = s.t;
        // 1. retire finished misses
        for (let i = mshr.length - 1; i >= 0; i--) if (mshr[i] <= t) mshr.splice(i, 1);
        // 2. drain write buffer when pressure is high or the request queue is idle
        if (wl > 0 && (wl > cfg.wbuf / 2 || ql === 0)) {
          const a = wA[wh], b = bankOf(a);
          if (bankFree[b] <= t) {
            bankFree[b] = t + cfg.mramWrite; openRow[b] = rowOf(a);
            tot.bankWrites++; tot.bankBusyCycles += cfg.mramWrite;
            const e = cfg.eMramWr * bitsPerLine; tot.eMram += e; win.eM += e;
            wh = (wh + 1) % cfg.wbuf; wl--;
          }
        }
        // 3. issue new request from the workload
        if (rng() < o.rate) {
          if (ql < cfg.inq) {
            const r = gen(); const k = (qh + ql) % cfg.inq;
            qW[k] = r[0]; qA[k] = r[1]; qT[k] = t; ql++;
          } else tot.issueBlocked++;
        }
        // 4. serve the head request
        if (ql > 0) {
          const isW = qW[qh], la = Math.floor(qA[qh] / line), t0 = qT[qh];
          const hit = lookup(la);
          let served = false;
          if (hit >= 0) {
            lru[hit] = t;
            if (isW) { dirty[hit] = 1; tot.writeHits++; const e = cfg.eSramWr * bitsPerLine; tot.eSram += e; win.eS += e; }
            else {
              tot.readHits++; const e = cfg.eSramRd * bitsPerLine; tot.eSram += e; win.eS += e;
              const lat = t - t0 + cfg.cacheHit; record(lat);
            }
            served = true;
          } else {
            const v = victim(la);
            const needWb = tags[v] !== -1 && dirty[v];
            if (needWb && wl >= cfg.wbuf) tot.stallWbuf++;
            else if (!isW && mshr.length >= cfg.mshr) tot.stallMshr++;
            else {
              if (needWb) { wA[(wh + wl) % cfg.wbuf] = tags[v]; wl++; }
              if (isW) {
                tot.writeMisses++;
                const e = cfg.eSramWr * bitsPerLine; tot.eSram += e; win.eS += e;
                tags[v] = la; dirty[v] = 1; lru[v] = t;
              } else {
                tot.readMisses++;
                const b = bankOf(la), row = rowOf(la);
                if (bankFree[b] > t) tot.bankConflicts++;
                const start = Math.max(t, bankFree[b]);
                const rowHit = openRow[b] === row;
                if (rowHit) tot.rowHits++;
                const lat = rowHit ? cfg.mramRowHit : cfg.mramRead;
                openRow[b] = row; bankFree[b] = start + lat; tot.bankBusyCycles += lat;
                tot.bankReads++;
                const doneAt = start + lat + cfg.cacheHit;
                mshr.push(doneAt); if (mshr.length > tot.mshrMax) tot.mshrMax = mshr.length;
                const e1 = cfg.eMramRd * bitsPerLine, e2 = cfg.eSramWr * bitsPerLine;
                tot.eMram += e1; win.eM += e1; tot.eSram += e2; win.eS += e2;
                tags[v] = la; dirty[v] = 0; lru[v] = t;
                record(doneAt - t0);
              }
              served = true;
            }
          }
          if (served) {
            tot.transactions++; tot.bytes += line; win.bytes += line; win.active++;
            tot.eLogic += cfg.eLogic; win.eL += cfg.eLogic;
            qh = (qh + 1) % cfg.inq; ql--;
          }
        }
        // 5. occupancy and leakage
        tot.qSum += ql; if (ql > tot.qMax) tot.qMax = ql;
        tot.wbSum += wl; if (wl > tot.wbMax) tot.wbMax = wl;
        win.q += ql; win.wb += wl;
        tot.eLeakSram += leakSramPerCycle; tot.eLeakMram += leakMramPerCycle;
        s.t++;
        if (s.t % o.window === 0) sample();
      }
      if (s.t >= o.cycles) s.done = true;
      return s.done;
    };

    function record(latCycles) {
      tot.latSumR += latCycles; tot.latN++; if (latCycles > tot.latMaxR) tot.latMaxR = latCycles;
      win.lat += latCycles; win.latN++;
      const ns = Math.min(2000, Math.round(latCycles * nsPerCycle)); hist[ns]++;
    }

    s.summary = function () {
      const c = Math.max(1, s.t), ns = c * nsPerCycle;
      const reads = tot.readHits + tot.readMisses, writes = tot.writeHits + tot.writeMisses;
      let p99 = 0, acc = 0; const target = tot.latN * 0.99;
      for (let i = 0; i < hist.length; i++) { acc += hist[i]; if (acc >= target) { p99 = i; break; } }
      const eDyn = tot.eSram + tot.eMram + tot.eLogic, eAll = eDyn + tot.eLeakSram + tot.eLeakMram;
      return {
        cycles: s.t, simTimeUs: ns / 1000,
        reads, writes, readHits: tot.readHits, readMisses: tot.readMisses, writeHits: tot.writeHits, writeMisses: tot.writeMisses,
        transactions: tot.transactions,
        hitRate: (tot.readHits + tot.writeHits) / Math.max(1, reads + writes),
        readHitRate: tot.readHits / Math.max(1, reads),
        latAvgNs: tot.latN ? tot.latSumR / tot.latN * nsPerCycle : 0,
        latMaxNs: tot.latMaxR * nsPerCycle, latP99Ns: p99,
        bwAvg: tot.bytes / ns, bwPeak: series.bandwidth.length ? Math.max(...series.bandwidth) : 0,
        bankReads: tot.bankReads, bankWrites: tot.bankWrites, rowHits: tot.rowHits,
        rowHitRate: tot.rowHits / Math.max(1, tot.bankReads), bankConflicts: tot.bankConflicts,
        bankUtil: tot.bankBusyCycles / (c * cfg.banks),
        qAvg: tot.qSum / c, qMax: tot.qMax, wbAvg: tot.wbSum / c, wbMax: tot.wbMax, mshrMax: tot.mshrMax,
        stallMshr: tot.stallMshr, stallWbuf: tot.stallWbuf, issueBlocked: tot.issueBlocked,
        pTurbo: (tot.eSram + tot.eLogic + tot.eLeakSram) / ns, pMem: (tot.eMram + tot.eLeakMram) / ns,
        pTotal: eAll / ns, pLeak: (tot.eLeakSram + tot.eLeakMram) / ns,
        energyUJ: eAll / 1e6, pJperByte: eAll / Math.max(1, tot.bytes),
      };
    };
  }

  root.MemSim = { Sim, PRESETS, PARAMS, WORKLOADS, parseTrace, traceWorkload };
})(typeof window !== "undefined" ? window : globalThis);
