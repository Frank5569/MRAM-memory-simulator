// Generates MemSim_User_Guide.docx. Run: NODE_PATH=<dir with docx module> node make_user_guide.js
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, Table, TableRow, TableCell,
  WidthType, ShadingType, BorderStyle, ImageRun, LevelFormat, Footer, Header, PageNumber,
  TableOfContents, PageBreak, TabStopType,
} = require("docx");

const FONT = "Arial", MONO = "Consolas";
const NAVY = "0F1B2D", BLUE = "1A6FB5", SOFT = "E8F2FB", ROW = "F4F7FA", LINE = "D7DDE5", INK = "1C2430", MUTED = "5A6573";
const TEXT_W = 9360; // 6.5 in

// ---------- inline markup: **bold**, `code` ----------
function runs(text, base = {}) {
  const out = [];
  const re = /(\*\*[^*]+\*\*|`[^`]+`)/g;
  let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(new TextRun({ text: text.slice(last, m.index), ...base }));
    const t = m[0];
    if (t.startsWith("**")) out.push(new TextRun({ text: t.slice(2, -2), bold: true, ...base }));
    else out.push(new TextRun({ text: t.slice(1, -1), font: MONO, size: (base.size || 21) - 1, ...base, font: MONO }));
    last = m.index + t.length;
  }
  if (last < text.length) out.push(new TextRun({ text: text.slice(last), ...base }));
  return out;
}
const P = (text, opts = {}) => new Paragraph({ children: runs(text, opts.run || {}), spacing: { after: 120 }, ...opts.para });
const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)] });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] });
const H3 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(t)] });
const bullet = (t, level = 0) => new Paragraph({ numbering: { reference: "bullets", level }, children: runs(t), spacing: { after: 60 } });
const step = (t, ref = "steps") => new Paragraph({ numbering: { reference: ref, level: 0 }, children: runs(t), spacing: { after: 80 } });
const code = (lines) => lines.map((l, i) => new Paragraph({
  children: [new TextRun({ text: l || " ", font: MONO, size: 18, color: INK })],
  shading: { type: ShadingType.CLEAR, fill: "F2F4F7", color: "auto" },
  spacing: { before: i === 0 ? 60 : 0, after: i === lines.length - 1 ? 160 : 0 },
  indent: { left: 200, right: 200 },
  keepLines: true, keepNext: i < lines.length - 1,
}));
const note = (label, text) => new Paragraph({
  children: [new TextRun({ text: label + "  ", bold: true, color: BLUE }), ...runs(text)],
  shading: { type: ShadingType.CLEAR, fill: SOFT, color: "auto" },
  border: { left: { style: BorderStyle.SINGLE, size: 24, color: BLUE, space: 8 } },
  spacing: { before: 120, after: 200 }, indent: { left: 160, right: 160 },
});
const caption = (t) => new Paragraph({ children: [new TextRun({ text: t, italics: true, size: 18, color: MUTED })], alignment: AlignmentType.CENTER, spacing: { before: 60, after: 240 } });

function image(file, widthPx) {
  const buf = fs.readFileSync(path.join(__dirname, file));
  // PNG size from IHDR
  const w = buf.readUInt32BE(16), h = buf.readUInt32BE(20);
  return new Paragraph({
    alignment: AlignmentType.CENTER, keepNext: true, spacing: { before: 120, after: 0 },
    children: [new ImageRun({ type: "png", data: buf, transformation: { width: widthPx, height: Math.round(widthPx * h / w) },
      altText: { title: file, description: file, name: path.basename(file) } })],
  });
}

const cellBorder = { style: BorderStyle.SINGLE, size: 4, color: LINE };
function table(headers, rows, widths, opts = {}) {
  const total = widths.reduce((a, b) => a + b, 0);
  const mk = (text, w, head, shade, bold) => new TableCell({
    width: { size: w, type: WidthType.DXA },
    shading: head ? { type: ShadingType.CLEAR, fill: NAVY, color: "auto" } : shade ? { type: ShadingType.CLEAR, fill: shade, color: "auto" } : undefined,
    margins: { top: 70, bottom: 70, left: 110, right: 110 },
    borders: { top: cellBorder, bottom: cellBorder, left: cellBorder, right: cellBorder },
    children: String(text).split("\n").map(line => new Paragraph({
      children: runs(line, head ? { bold: true, color: "FFFFFF", size: 19 } : { size: 19, bold: !!bold }),
      spacing: { after: 0 },
    })),
  });
  const trs = [new TableRow({ tableHeader: true, cantSplit: true, children: headers.map((h, i) => mk(h, widths[i], true)) })];
  rows.forEach((r, ri) => {
    if (r.group) {
      trs.push(new TableRow({ cantSplit: true, children: [new TableCell({
        width: { size: total, type: WidthType.DXA }, columnSpan: widths.length,
        shading: { type: ShadingType.CLEAR, fill: SOFT, color: "auto" },
        margins: { top: 60, bottom: 60, left: 110, right: 110 },
        borders: { top: cellBorder, bottom: cellBorder, left: cellBorder, right: cellBorder },
        children: [new Paragraph({ children: [new TextRun({ text: r.group, bold: true, color: BLUE, size: 19 })], spacing: { after: 0 } })],
      })] }));
      return;
    }
    trs.push(new TableRow({ cantSplit: true, children: r.map((c, i) => mk(c, widths[i], false, ri % 2 ? ROW : undefined, i === 0 && opts.boldFirst !== false)) }));
  });
  return new Table({ width: { size: total, type: WidthType.DXA }, columnWidths: widths, rows: trs });
}
const gap = () => new Paragraph({ children: [], spacing: { after: 120 } });

// ---------- content ----------
const children = [];

// Title block
children.push(
  new Paragraph({ children: [new TextRun({ text: "MEMSIM · USER GUIDE", bold: true, color: BLUE, size: 20, characterSpacing: 40 })], spacing: { before: 600, after: 120 } }),
  new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun("How to Run MemSim")] }),
  new Paragraph({ children: [new TextRun({ text: "MRAM memory-engine simulator demo: running simulations, reading the results, and what every parameter means", size: 26, color: MUTED })], spacing: { after: 360 } }),
  new Paragraph({ children: [new TextRun({ text: "Author: ", color: MUTED }), new TextRun({ text: "Feng Liu", bold: true }), new TextRun({ text: "     Date: ", color: MUTED }), new TextRun({ text: "November 28, 2026", bold: true }), new TextRun({ text: "     Version: ", color: MUTED }), new TextRun({ text: "1.0 (demo)", bold: true })],
    border: { top: { style: BorderStyle.SINGLE, size: 6, color: LINE, space: 8 } }, spacing: { after: 240 } }),
  note("Important.", "MemSim is a demo. Every timing, energy and leakage value in it is an **estimate** taken from public ranges, not measured silicon data. Use it to compare design options and to show the simulation workflow, not to quote performance."),
  new Paragraph({ children: [new TextRun({ text: "Contents", bold: true, size: 26, color: NAVY })], spacing: { before: 240, after: 120 } }),
  new TableOfContents("Contents", { hyperlink: true, headingStyleRange: "1-2" }),
  new Paragraph({ children: [new PageBreak()] }),
);

// 1. Overview
children.push(
  H1("1. What MemSim Is"),
  P("MemSim simulates an AI memory subsystem built from two parts: a small, fast **SRAM cache** (called the **Turbo Engine**) in front of a larger, non-volatile **MRAM** array. You choose a hardware configuration and a workload, run the simulation, and watch power, latency, bandwidth and cache behavior update live. Finished runs are saved so you can compare designs side by side, for example 28nm against 22nm."),
  P("It follows the same workflow as a production SystemC simulation platform, but runs entirely in a web browser:"),
  step("**Configure:** pick or edit a hardware configuration.", "flow"),
  step("**Load workload:** pick a built-in AI workload or upload a memory-access trace.", "flow"),
  step("**Simulate:** run the model for a set number of clock cycles.", "flow"),
  step("**Inspect metrics:** read the live charts and tables.", "flow"),
  step("**Compare runs:** put finished runs side by side in Run history.", "flow"),
  P("The five steps are shown as a strip at the top of the dashboard. Completed steps turn green and the current step is outlined."),
);

// 2. Getting started
children.push(
  H1("2. Getting Started"),
  H2("2.1 Opening MemSim"),
  P("There are two ways to open it. Both run the same code."),
  table(["Option", "How", "Notes"], [
    ["Online (recommended)", "Open the link: claude.ai/artifact/9ia47Tg9sVCgeBRZVDWGJh", "Private until the owner shares it from the page's Share menu"],
    ["Local file", "Double-click `demo/MemSim_Demo.html` in the STT_MRAM_node_scaling folder", "Opens in your default browser (Chrome, Edge, Safari or Firefox). No installation or internet needed, apart from web fonts"],
  ], [2000, 4100, 3260]),
  gap(),
  P("To open a specific view directly, add one of these to the end of the link or file path: `#dashboard`, `#history` or `#config`."),
  H2("2.2 What you see on first open"),
  P("MemSim starts a short demo run automatically (named `demo_22nm_kws`: the 22nm preset with the keyword-spotting workload), so the dashboard fills with live data within a few seconds. Run history already contains two example runs, a 28nm and a 22nm vision-CNN run, selected for comparison."),
  H2("2.3 Files"),
  table(["File (in demo folder)", "What it is"], [
    ["MemSim_Demo.html", "The complete app in one file. This is what you open."],
    ["engine.js", "The simulation model: configurations, workloads and the cycle-by-cycle simulator. Can also run without a browser (see Section 10)."],
    ["app_template.html", "The dashboard (layout, charts, tables, run history, configuration editor)."],
    ["build.py", "Combines engine.js and app_template.html into MemSim_Demo.html. Run `python3 build.py` after editing either file."],
    ["shots/", "Screenshots used in this guide and in the plan PDF."],
  ], [2600, 6760]),
);

// 3. Running a simulation
children.push(
  H1("3. Running a Simulation"),
  image("shots/dashboard_crop.png", 600),
  caption("Figure 1. The dashboard after a finished run: workflow strip, run bar, KPI tiles and live charts."),
  H2("3.1 Start a new run"),
  step("On the **Dashboard**, click **New run** (top right of the run bar)."),
  step("Fill in the **New simulation run** dialog (fields explained in Table 1)."),
  step("Click **Start simulation**. The dialog closes and the run starts immediately."),
  step("Watch the progress bar and live charts. When the status pill changes to **Complete**, the run is saved to Run history."),
  new Paragraph({ children: [new TextRun({ text: "Table 1. New run dialog fields", bold: true, size: 19, color: MUTED })], spacing: { before: 160, after: 80 }, keepNext: true }),
  table(["Field", "What it means", "Tips"], [
    ["Run name", "A label for this run, shown on the dashboard and in Run history. Filled in automatically with the date and time.", "Use a descriptive name such as `22nm_cnn_256KB` so runs are easy to tell apart later."],
    ["Configuration", "The hardware being simulated: one of the three presets or a custom configuration you created.", "See Section 6 for every parameter."],
    ["Workload", "The memory traffic the hardware has to serve: a built-in AI workload or an uploaded trace.", "Choosing a workload also sets its default request rate. See Section 4."],
    ["Trace file", "Appears only when the workload is **Upload a trace file**. A text file listing memory accesses.", "Format in Section 4.2."],
    ["Simulated cycles", "How long to simulate: 1, 2 or 5 million controller clock cycles.", "At 1 GHz, 2 million cycles is 2 ms of hardware time. Longer runs smooth out the averages but take longer."],
    ["Request rate", "How often the workload sends a memory request: 0.3 to 0.9 requests per clock cycle.", "Higher rates stress the memory. Above the system's capacity, queues fill and latency climbs sharply."],
  ], [1700, 4060, 3600]),
  gap(),
  H2("3.2 Run controls"),
  table(["Control", "What it does"], [
    ["Pause / Resume", "Stops and restarts the simulation. Charts and tables keep the values reached so far."],
    ["Speed: slow / normal / fast", "How many cycles are simulated per screen refresh (10,000 / 40,000 / 200,000). It changes only how fast the run plays, never the results."],
    ["New run", "Opens the dialog to start another run. Starting a new run replaces the one on the dashboard; finished runs stay in Run history."],
  ], [2600, 6760]),
  gap(),
  note("Tip.", "If your system is set to reduce motion (an accessibility setting), MemSim runs the whole simulation instantly instead of playing it live."),
);

// 4. Workloads
children.push(
  H1("4. Workloads"),
  P("A workload is the stream of memory reads and writes that the AI processor sends to the memory subsystem. MemSim generates four typical edge-AI patterns, or replays your own trace. Each address is rounded to a 64-byte cache line."),
  new Paragraph({ children: [new TextRun({ text: "Table 2. Built-in workloads", bold: true, size: 19, color: MUTED })], spacing: { before: 120, after: 80 }, keepNext: true }),
  table(["Workload", "Access pattern", "Default rate", "What to expect"], [
    ["Keyword spotting (model fits in cache)", "180 KB of weights read in a loop (70% of requests) plus a 32 KB activation buffer (30%, of which 40% are writes)", "0.5", "Nearly everything hits the cache after warm-up: very low latency and low MRAM power. Shows the best case."],
    ["Vision CNN inference (6 MB weights)", "6 MB of weights read in order (55%) plus a 192 KB activation working set (45%, 40% writes)", "0.6", "Weight reads miss the cache but often hit the MRAM row buffer. A realistic mid-size model."],
    ["Small transformer decode (24 MB weights + KV cache)", "Weight streaming (60%), KV-cache appends as writes (10%), and reads from the most recent 2 MB of the KV cache (30%)", "0.7", "Heavy MRAM traffic, including writes. Shows how write latency and the write buffer limit performance."],
    ["Random-access stress (64 MB)", "Uniform random 64-byte accesses over 64 MB, 30% writes", "0.5", "Worst case: almost no cache or row-buffer hits. Queues fill and latency rises sharply."],
  ], [2050, 3400, 1000, 2910]),
  gap(),
  H2("4.2 Uploading your own trace"),
  P("Choose **Upload a trace file…** in the Workload list, then pick a plain-text file. Each line is one access: an operation (`R` for read, `W` for write) followed by an address in hexadecimal (`0x…`) or decimal. Spaces, commas or semicolons can separate the two. Lines starting with `#` are comments. The trace is replayed in a loop for as many cycles as you choose."),
  ...code(["# example trace", "R 0x00000000", "R 0x00000040", "W 0x04000100", "R,1720384", "W;0x1a2b40"]),
  P("If no valid line is found, the dialog shows an error and the run does not start."),
);

// 5. Reading results
children.push(
  H1("5. Reading the Results"),
  H2("5.1 KPI tiles"),
  table(["Tile", "Meaning"], [
    ["Avg power", "Average total power of the memory subsystem over the run so far, in milliwatts: MRAM plus Turbo Engine plus controller, including leakage."],
    ["Avg read latency", "Average time from when a read request is issued until its data is returned, in nanoseconds. Includes time spent waiting in the request queue."],
    ["Peak bandwidth", "Highest data rate delivered in any sampling window, in GB/s (64 bytes per completed request)."],
    ["Cache hit rate", "Share of all requests (reads and writes) served by the Turbo Engine without going to MRAM."],
    ["Transactions", "Total number of requests completed."],
    ["Energy per byte", "Total energy divided by bytes delivered, in picojoules per byte. The fairest single number for comparing configurations, because it doesn't depend on clock speed or run length."],
  ], [2300, 7060]),
  gap(),
  H2("5.2 Charts"),
  P("All charts plot against simulated clock cycles. Each point is one sampling window (the run is split into about 200 windows). Hover over a chart to see exact values at that point."),
  table(["Chart", "What it shows", "How to read it"], [
    ["Read latency", "Average read latency in each window, ns", "Flat and low is good. A spike at the start is cache warm-up. A rising line means queues are building up."],
    ["Bandwidth", "Data delivered in each window, GB/s", "Should follow the request rate. A drop means the memory can't keep up."],
    ["Read hits", "Cumulative reads served by the Turbo Engine", "A steeper slope means more reads are hitting the cache."],
    ["Read misses", "Cumulative reads that had to go to MRAM", "A flat line after warm-up means the working set fits in the cache."],
    ["Power", "Power in each window: Memory (MRAM) and Turbo Engine + controller, mW", "Shows which block dominates. MRAM power rises with misses and write-backs."],
    ["Queue occupancy", "Average entries waiting in the request queue and in the write buffer", "Values near the queue depth mean the system is saturated."],
  ], [1800, 3460, 4100]),
  gap(),
  H2("5.3 Metric tables"),
  table(["Table / metric", "Meaning"], [
    { group: "Read & write performance" },
    ["Read hits / misses", "Reads served by the cache vs. reads that needed MRAM"],
    ["Write hits / misses", "Writes to a line already in the cache vs. writes that had to allocate a new line"],
    ["Read hit rate", "Read hits divided by all reads"],
    ["Avg / p99 / max read latency", "Average, 99th-percentile and worst read latency in ns. p99 means 99% of reads were this fast or faster."],
    ["Average bandwidth", "Bytes delivered divided by total simulated time, GB/s"],
    { group: "Memory (MRAM banks)" },
    ["Bank reads", "Reads sent to the MRAM array (one per read miss)"],
    ["Bank writes (write-backs)", "Modified cache lines written back to MRAM when evicted"],
    ["Row-buffer hits / hit rate", "Bank reads that found their data already in the bank's row buffer, so they finished faster"],
    ["Bank conflicts", "Bank reads that had to wait because the bank was still busy with an earlier operation"],
    ["Average bank utilization", "Share of time the MRAM banks were busy reading or writing"],
    { group: "Buffer utilization" },
    ["Request queue avg / max", "Requests waiting to be served, compared with the queue depth"],
    ["Write buffer avg / max", "Write-backs waiting to be written to MRAM, compared with the buffer depth"],
    ["Outstanding misses (max)", "Most read misses in flight at once, compared with the MSHR limit"],
    ["Stall cycles: miss slots full", "Cycles the controller couldn't accept a read miss because all miss slots were in use"],
    ["Stall cycles: write buffer full", "Cycles the controller couldn't evict a modified line because the write buffer was full"],
    ["Requests blocked at issue", "Requests the workload wanted to send while the request queue was full"],
    { group: "Power & energy" },
    ["Average total power", "Total energy divided by simulated time, mW"],
    ["Memory (MRAM)", "MRAM read/write energy plus MRAM periphery standby power"],
    ["Turbo Engine + controller", "SRAM read/write energy, controller energy and SRAM leakage"],
    ["of which leakage / standby", "The part of total power that is drawn even with no traffic"],
    ["Total energy", "All energy used during the run, µJ"],
    ["Energy per byte delivered", "Total energy divided by bytes delivered, pJ/B"],
  ], [3300, 6060]),
);

// 6. Parameters
const params = [
  { group: "Timing" },
  ["Controller clock", "GHz", "1.0", "0.8", "Clock speed of the memory controller. All cycle counts below are in this clock.", "Higher clock: more bandwidth and shorter times in ns, but more requests per second, so more power."],
  { group: "Turbo Engine (SRAM cache)" },
  ["Turbo Engine size", "KB", "256", "256", "Capacity of the SRAM cache in front of the MRAM.", "Bigger: more hits and less MRAM traffic, but more SRAM leakage and chip area."],
  ["Cache associativity", "ways", "8", "8", "How many places in the cache a given line can be stored.", "Higher: fewer conflict misses; little effect beyond 8."],
  ["Cache hit latency", "cycles", "2", "2", "Time to return data that is already in the cache.", "Sets the best-case latency."],
  { group: "MRAM" },
  ["MRAM banks", "banks", "16", "16", "Independent MRAM sub-arrays that can work in parallel. Lines are spread across banks.", "More banks: fewer bank conflicts and more parallel misses."],
  ["MRAM row (page) buffer", "bytes", "1024", "1024", "Data latched in each bank after a read. Nearby reads can be served from it quickly.", "Bigger: more row-buffer hits for sequential traffic."],
  ["MRAM read latency", "cycles", "10", "12", "Time to read a line from the MRAM array (row-buffer miss).", "Dominates latency for workloads that miss the cache."],
  ["MRAM row-buffer hit latency", "cycles", "4", "5", "Time to read a line that is already in the row buffer.", "Lower: faster sequential weight streaming."],
  ["MRAM write latency", "cycles", "30", "36", "Time the bank is busy writing a line. STT-MRAM writes are much slower than reads.", "Higher: banks stay busy longer; the write buffer fills on write-heavy workloads."],
  { group: "Controller" },
  ["Outstanding misses (MSHRs)", "entries", "16", "16", "How many read misses can be in progress at the same time.", "More: higher bandwidth on miss-heavy workloads; too few causes stalls."],
  ["Write buffer depth", "entries", "32", "32", "Space for write-backs waiting to go to MRAM.", "Deeper: absorbs write bursts; full buffer stalls the controller."],
  ["Request queue depth", "entries", "64", "64", "Space for incoming requests waiting to be served.", "Deeper: fewer blocked requests, but queued requests add latency."],
  { group: "Energy" },
  ["SRAM read energy", "pJ/bit", "0.05", "0.07", "Energy to read one bit from the Turbo Engine.", "Drives Turbo Engine power on cache-friendly workloads."],
  ["SRAM write energy", "pJ/bit", "0.06", "0.08", "Energy to write one bit into the Turbo Engine, including cache fills.", "As above, for writes and fills."],
  ["MRAM read energy", "pJ/bit", "0.25", "0.35", "Energy to read one bit from the MRAM array.", "Drives MRAM power on read-miss-heavy workloads."],
  ["MRAM write energy", "pJ/bit", "1.5", "2.5", "Energy to write one bit into MRAM. The biggest energy cost in MRAM.", "Drives MRAM power on write-heavy workloads; the main reason 22nm beats 28nm."],
  ["Controller energy per request", "pJ", "2.0", "2.8", "Energy used by control logic for each completed request.", "Adds a fixed cost per request."],
  { group: "Leakage" },
  ["SRAM leakage", "µW/KB", "15", "26", "Power the SRAM cache draws all the time, per KB of capacity.", "Multiplied by cache size. Matters most at low traffic."],
  ["MRAM periphery standby", "mW", "0.5", "0.8", "Standby power of MRAM support circuits. The MRAM cells themselves need no power to keep data.", "A small fixed cost."],
];
children.push(
  H1("6. Configuration Parameters"),
  P("A configuration describes the hardware. MemSim ships with three presets; the third, **22nm eMRAM · 64 KB Turbo Engine**, is the 22nm preset with a 64 KB cache, for studying cache size. Table 3 lists every parameter with the 22nm and 28nm preset values. The **Configurations** view in MemSim also shows the basis of each estimate."),
  new Paragraph({ children: [new TextRun({ text: "Table 3. Parameters, preset values and meaning", bold: true, size: 19, color: MUTED })], spacing: { before: 120, after: 80 }, keepNext: true }),
  table(["Parameter", "Unit", "22nm", "28nm", "What it means", "Effect of increasing it"], params, [1650, 780, 760, 760, 2800, 2610]),
  gap(),
  note("Units.", "A cycle is one controller clock period: 1 ns at 1 GHz, 1.25 ns at 0.8 GHz. So 28nm's 12-cycle MRAM read is 15 ns and its 36-cycle write is 45 ns. Energies are per bit; one 64-byte line is 512 bits."),
  H2("6.2 Creating your own configuration"),
  P("Presets can't be edited, so you work on a copy:"),
  step("Open the **Configurations** view.", "cfg"),
  step("Select the preset closest to what you want, then click **Duplicate to edit**.", "cfg"),
  step("Rename it in the **Name** field and change any values. Changes save as soon as you leave a field. Whole-number parameters (banks, queue depths, latencies in cycles) are rounded automatically; zero or negative values are rejected.", "cfg"),
  step("Start a **New run** and pick your configuration from the list.", "cfg"),
  P("Custom configurations and Run history are stored in your browser only. They don't sync to other computers, and they are lost if you clear your browser's site data or use a private window. **Delete** removes a custom configuration."),
  image("shots/config_crop.png", 560),
  caption("Figure 2. The Configurations view with the 22nm preset selected."),
);

// 7. Comparing
children.push(
  H1("7. Comparing Runs"),
  step("Open **Run history**. Every completed run is listed, newest first, with its power, latency, hit rate and bandwidth (up to 40 runs are kept).", "cmp"),
  step("Tick the box next to two or more runs.", "cmp"),
  step("The **Comparison** table below lists 11 metrics for each selected run. The best value in each row is shown in green: lowest for power, latency, energy and stalls, highest for bandwidth and hit rates.", "cmp"),
  P("**Clear history** removes all runs. Click it twice within three seconds to confirm."),
  image("shots/history_crop.png", 600),
  caption("Figure 3. Run history with the 28nm and 22nm vision-CNN example runs compared."),
  note("Compare fairly.", "Change one thing at a time (configuration or workload, not both) and keep the same number of cycles and request rate. Because the presets use different clock speeds, compare **energy per byte** and **latency in ns** rather than raw power."),
);

// 8. Example studies
children.push(
  H1("8. Example Studies"),
  H3("Study A: 28nm vs. 22nm"),
  P("Run the **Vision CNN** workload with each node preset, 2 million cycles, default rate. Expected result with the estimated parameters: energy per byte falls from about 5.4 to 3.5 pJ/B and average read latency from about 15.6 to 9.7 ns."),
  H3("Study B: How much cache is enough?"),
  P("Run **Keyword spotting** with **22nm · 256 KB** and **22nm · 64 KB**. The 180 KB model fits in 256 KB but not in 64 KB, so the hit rate drops from about 99.7% to about 14% and power rises from about 19 mW to about 100 mW."),
  H3("Study C: Sensitivity to MRAM write energy"),
  P("Duplicate the 22nm preset and change **MRAM write energy** from 1.5 to 3.0 and then 5.0 pJ/bit. Run the **Transformer decode** workload each time and compare MRAM power. This shows how much the result depends on one uncertain estimate."),
  H3("Study D: Finding the saturation point"),
  P("Run **Random-access stress** at request rates 0.3, 0.5 and 0.7. Watch the request queue chart and the p99 latency: past the point where MRAM banks can't keep up, queues fill and latency rises steeply."),
);

// 9. How the model works
children.push(
  H1("9. How the Model Works"),
  P("Every clock cycle, the simulator does the following:"),
  step("Frees any miss slots whose MRAM read has finished.", "model"),
  step("Writes one waiting write-back to MRAM if its bank is free and either the write buffer is more than half full or no requests are waiting.", "model"),
  step("Lets the workload issue a new request, with probability equal to the request rate, if the request queue has space.", "model"),
  step("Serves the oldest waiting request. **Cache hit:** done after the hit latency. **Read miss:** reads the line from its MRAM bank (faster if it is already in the row buffer, delayed if the bank is busy), fills the cache, and evicts the least recently used line; a modified evicted line goes to the write buffer. **Write miss:** allocates the line in the cache without reading MRAM.", "model"),
  step("Adds leakage for that cycle and updates the statistics.", "model"),
  P("**Power** in each window is the energy used in that window divided by its length, plus leakage. A picojoule per nanosecond is exactly one milliwatt, so the arithmetic is direct."),
  P("**Simplifications** compared with a production SystemC model: one request is served per cycle; cache lines are fixed at 64 bytes; bank mapping is simple interleaving; MRAM writes use the cache write-back policy only; power modes, endurance management and near-memory compute are not modeled; and the results depend on the estimated parameters."),
);

// 10. Headless
children.push(
  H1("10. Running Without a Browser"),
  P("The model in `engine.js` has no user-interface code, so it can run from a script with Node.js. This is useful for parameter sweeps."),
  ...code([
    "// sweep.js  -  run with:  node sweep.js",
    "require('./engine.js');",
    "const { Sim, PRESETS, WORKLOADS } = globalThis.MemSim;",
    "for (const cfg of PRESETS) {",
    "  const wl = WORKLOADS.find(w => w.id === 'cnn');",
    "  const sim = new Sim(cfg, wl, { cycles: 2e6 });",
    "  sim.step(2e6);",
    "  const r = sim.summary();",
    "  console.log(cfg.name, r.pTotal.toFixed(1), 'mW', r.pJperByte.toFixed(2), 'pJ/B');",
    "}",
  ]),
  P("`Sim` options: `cycles` (default 2,000,000), `rate` (requests per cycle; defaults to the workload's rate), `window` (cycles per chart sample, default 10,000) and `seed` (random seed, default 7; the same seed gives identical results). `summary()` returns every metric shown on the dashboard."),
);

// 11. Troubleshooting
children.push(
  H1("11. Troubleshooting"),
  table(["Problem", "Cause and fix"], [
    ["Run history or custom configurations disappeared", "They are stored in the browser. Clearing site data, using a private window, or opening MemSim in a different browser starts fresh."],
    ["The trace upload says no valid lines were found", "Each line must start with R or W followed by an address. Check for headers without # or unsupported separators."],
    ["Latency keeps climbing during a run", "The request rate is above what the configuration can serve. Lower the rate, add banks or MSHRs, or use a bigger cache."],
    ["Charts look flat or empty at the start", "The first few percent of a run is simulated before the first screen update. Wait a moment or choose a faster speed."],
    ["Results differ from measured silicon", "Expected: the parameters are estimates. Replace them with measured values in a custom configuration when data becomes available."],
  ], [3200, 6160]),
  gap(),
  H1("12. Glossary"),
  table(["Term", "Meaning"], [
    ["MRAM / STT-MRAM", "Magnetoresistive RAM; non-volatile memory that stores bits in magnetic tunnel junctions. STT = spin-transfer torque writing."],
    ["Turbo Engine", "Name used here for the SRAM cache in front of the MRAM (after the block shown in Numem's AIME demo)."],
    ["Cache line", "The 64-byte unit moved between cache and MRAM."],
    ["Hit / miss", "Whether requested data was already in the cache."],
    ["Row buffer", "Latch in each MRAM bank holding the last row read; later reads of the same row are faster."],
    ["Bank conflict", "A request that must wait because its bank is busy."],
    ["MSHR", "Miss status holding register; one slot per read miss in progress."],
    ["Write-back", "Writing a modified cache line to MRAM when it is evicted."],
    ["p99 latency", "The latency that 99% of reads meet or beat."],
    ["Leakage", "Power drawn even when idle; SRAM leaks, while MRAM cells keep data with no power."],
  ], [2300, 7060]),
);

// ---------- document ----------
const doc = new Document({
  creator: "Feng Liu", title: "How to Run MemSim", description: "MemSim user guide",
  styles: {
    default: { document: { run: { font: FONT, size: 21, color: INK }, paragraph: { spacing: { line: 276 } } } },
    paragraphStyles: [
      { id: "Title", name: "Title", basedOn: "Normal", next: "Normal", run: { font: FONT, size: 52, bold: true, color: NAVY }, paragraph: { spacing: { before: 0, after: 120 }, keepNext: true } },
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 32, bold: true, color: NAVY }, paragraph: { spacing: { before: 360, after: 140 }, keepNext: true, outlineLevel: 0, border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: BLUE, space: 4 } } } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 25, bold: true, color: BLUE }, paragraph: { spacing: { before: 240, after: 100 }, keepNext: true, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 22, bold: true, color: NAVY }, paragraph: { spacing: { before: 200, after: 80 }, keepNext: true, outlineLevel: 2 } },
    ],
  },
  numbering: { config: [
    { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
    ...["steps", "flow", "cfg", "cmp", "model"].map(ref => ({ reference: ref, levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] })),
  ] },
  features: { updateFields: true },
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    headers: { default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: "MemSim User Guide", size: 16, color: MUTED })] })] }) },
    footers: { default: new Footer({ children: [new Paragraph({
      tabStops: [{ type: TabStopType.RIGHT, position: TEXT_W }],
      children: [new TextRun({ text: "Feng Liu · November 28, 2026 · Demo model: all parameters are estimates", size: 16, color: MUTED }), new TextRun({ text: "\tPage ", size: 16, color: MUTED }), new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTED })],
    })] }) },
    children,
  }],
});

Packer.toBuffer(doc).then(buf => {
  const out = path.join(__dirname, "..", "MemSim_User_Guide.docx");
  fs.writeFileSync(out, buf);
  console.log("wrote", out, buf.length, "bytes");
});
