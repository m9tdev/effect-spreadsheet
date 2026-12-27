/**
 * Whole-file reads in real browsers (Chromium and Firefox through
 * Playwright), the way `read-file.ts` reads them in Node: `Spreadsheet.read`,
 * then every row of every sheet. Several variants (of the page, of the
 * library, or main's code from another checkout) run side by side, one tab
 * each, alternating run by run; medians are printed per browser, file and
 * variant. An untimed check run per variant hashes every row and cell (the
 * fingerprint of read-file.ts); timed runs only count rows and cells and sum
 * the numbers and text lengths, so they time the library rather than the
 * hash. Every variant must give the same fingerprint, and every timed run
 * the same counts and sum. Not a test: the numbers depend on the machine and
 * its load.
 *
 * Playwright and esbuild are not dependencies of this repo: install them
 * anywhere and point `BENCH_TOOLS` at that folder, e.g.
 *   npm i --prefix ~/bench-tools playwright esbuild
 *   npx --prefix ~/bench-tools playwright install chromium firefox
 *   BENCH_TOOLS=~/bench-tools node scripts/bench/browser-read.ts [options] FILE...
 * Options:
 *   --browsers chromium,firefox   (default chromium,firefox; "node" reads in this
 *                                 process with the page's own code, for variants of
 *                                 this checkout without a shim or patches)
 *   --variants this,shim          (default this; see `variants` below)
 *   --base DIR                    adds the variant "main": the page bundled from the
 *                                 checkout in DIR (this page is copied there first)
 *   --rounds N                    timed runs per variant (default 7), after one untimed check run
 *   --phase rows|rowsEffects|rowsMapEffect|records   (default rows; rowsEffects: one
 *                                 Effect per cell, as an app written in Effect might;
 *                                 rowsMapEffect: Stream.mapEffect per row; records:
 *                                 toRecords of the first sheet)
 * CPU is the user+system time of the browser's processes, and rssMB the
 * growth of their summed resident memory over the run, peak against start
 * (Linux /proc only). The page counts the zero-delay timeouts the read
 * scheduled and those that fired 3 ms late or more (clamped).
 */
import { copyFileSync, readdirSync, readFileSync } from "node:fs"
import { createServer } from "node:http"
import { createRequire } from "node:module"
import { loadavg } from "node:os"
import { basename, join } from "node:path"

// ---- tools, loaded from BENCH_TOOLS (only what is used is typed) ----
interface EsbuildPlugin {
  readonly name: string
  readonly setup: (build: {
    readonly onLoad: (
      options: { readonly filter: RegExp },
      callback: (args: { readonly path: string }) => { readonly contents: string; readonly loader: "ts" } | undefined
    ) => void
  }) => void
}
interface Esbuild {
  readonly build: (options: Record<string, unknown> & { readonly plugins?: ReadonlyArray<EsbuildPlugin> }) => Promise<{
    readonly outputFiles: ReadonlyArray<{ readonly text: string }>
  }>
}
interface Page {
  readonly goto: (url: string) => Promise<unknown>
  readonly evaluate: <R, A>(f: (arg: A) => R | Promise<R>, arg: A) => Promise<R>
  readonly waitForFunction: (expression: string) => Promise<unknown>
  readonly bringToFront: () => Promise<void>
}
interface Browser {
  readonly version: () => string
  readonly newPage: () => Promise<Page>
  readonly close: () => Promise<void>
}
interface BrowserType {
  readonly launch: (options?: Record<string, unknown>) => Promise<Browser>
}
const tools = createRequire(join(process.env["BENCH_TOOLS"] ?? process.cwd(), "package.json"))
const esbuild = tools("esbuild") as Esbuild
const playwright = tools("playwright") as Record<string, BrowserType>

// ---- arguments ----
const args = process.argv.slice(2)
let browsers = ["chromium", "firefox"]
let variantNames = ["this"]
let baseDir: string | undefined
let rounds = 7
let phase: "rows" | "rowsEffects" | "rowsMapEffect" | "records" = "rows"
const files: Array<string> = []
// progress: i increases by 1 or 2 each turn, up to args.length
for (let i = 0; i < args.length; i++) {
  const arg = args[i]!
  if (arg === "--browsers") browsers = args[++i]!.split(",")
  else if (arg === "--variants") variantNames = args[++i]!.split(",")
  else if (arg === "--rounds") rounds = Number(args[++i])
  else if (arg === "--phase") {
    const value = args[++i]
    phase = value === "records" || value === "rowsEffects" || value === "rowsMapEffect" ? value : "rows"
  }
  else if (arg === "--base") baseDir = args[++i]
  else files.push(arg)
}

// ---- variants ----
/** A text replacement in one source file at bundle time; it must match. */
interface Patch {
  readonly file: RegExp
  readonly from: string
  readonly to: string
}
interface Variant {
  /** Give the page a `setImmediate` over `MessageChannel` before the library loads. */
  readonly shim?: boolean
  readonly patches?: ReadonlyArray<Patch>
  /** Run the read on a `MixedScheduler` over `MessageChannel`, as an app can provide. */
  readonly scheduler?: "channel"
  /** The checkout whose page and library are bundled (default: this one). */
  readonly root?: string
}
/** This checkout with another `CHUNK_CELLS` (most cells per chunk of rows). */
const cells = (n: number): Variant => ({
  patches: [{ file: /internal\/rowChunks\.ts$/, from: "export const CHUNK_CELLS = 1024", to: `export const CHUNK_CELLS = ${n}` }]
})
const here = new URL("../..", import.meta.url).pathname
const variants: Record<string, Variant> = {
  this: {},
  shim: { shim: true },
  channelScheduler: { scheduler: "channel" },
  cells512: cells(512),
  cells2048: cells(2048),
  cells4096: cells(4096),
  ...(baseDir === undefined ? {} : { main: { root: baseDir } })
}
if (baseDir !== undefined && !variantNames.includes("main")) variantNames.push("main")
for (const name of variantNames) if (variants[name] === undefined) throw new Error(`unknown variant ${name}`)

const pageOf = (root: string) => join(root, "scripts/bench/browser-read-page.ts")
for (const name of variantNames) {
  const root = variants[name]!.root
  if (root !== undefined) copyFileSync(pageOf(here), pageOf(root))
}
const patching = (patches: ReadonlyArray<Patch>): EsbuildPlugin => ({
  name: "bench-patches",
  setup: (build) =>
    build.onLoad({ filter: /\.ts$/ }, (args) => {
      const mine = patches.filter((patch) => patch.file.test(args.path))
      if (mine.length === 0) return undefined
      let contents = readFileSync(args.path, "utf8")
      for (const patch of mine) {
        if (!contents.includes(patch.from)) throw new Error(`patch not found in ${args.path}: ${patch.from}`)
        contents = contents.replace(patch.from, patch.to)
      }
      return { contents, loader: "ts" }
    })
})
const bundle = async (variant: Variant) => {
  const result = await esbuild.build({
    entryPoints: [pageOf(variant.root ?? here)],
    bundle: true,
    write: false,
    format: "iife",
    platform: "browser",
    target: "es2022",
    plugins: [patching(variant.patches ?? [])]
  })
  return result.outputFiles[0]!.text
}

/** Counts timers and messages for the page (see `TaskCounters` there); optionally a `setImmediate`. */
const counting = `<script>{
const c=globalThis.benchTasks={on:false,timeouts:0,zeroTimeouts:0,zeroWaitMs:0,zeroLate:0,messages:0,immediates:0};
const st=globalThis.setTimeout;
globalThis.setTimeout=function(f,d,...a){if(!c.on)return st(f,d,...a);c.timeouts++;
if(!(d>0)){c.zeroTimeouts++;const t=performance.now();return st(function(){const w=performance.now()-t;c.zeroWaitMs+=w;if(w>=3)c.zeroLate++;
if(typeof f==="function")f(...a)},0)}return st(f,d,...a)};
const pm=MessagePort.prototype.postMessage;
MessagePort.prototype.postMessage=function(...a){if(c.on)c.messages++;return pm.apply(this,a)};
const wm=globalThis.postMessage;
globalThis.postMessage=function(...a){if(c.on)c.messages++;return wm.apply(this,a)};
}</script>`
const shim = `<script>{const c=globalThis.benchTasks;const q=[];const ch=new MessageChannel();ch.port1.onmessage=()=>{const f=q.shift();f&&f()};` +
  `globalThis.setImmediate=(f)=>{if(c.on)c.immediates++;q.push(f);ch.port2.postMessage(0);return f};` +
  `globalThis.clearImmediate=(f)=>{const i=q.indexOf(f);if(i>=0)q[i]=()=>{}}}</script>`

const served = new Map<string, { readonly type: string; readonly body: string | Uint8Array }>()
for (const name of variantNames) {
  const variant = variants[name]!
  served.set(`/${name}/`, {
    type: "text/html",
    body: `<!doctype html><meta charset="utf-8">${counting}${variant.shim === true ? shim : ""}` +
      `<script src="/${name}/bench.js"></script>`
  })
  served.set(`/${name}/bench.js`, { type: "text/javascript", body: await bundle(variant) })
}
files.forEach((file, i) => {
  served.set(`/file/${i}`, { type: "application/octet-stream", body: new Uint8Array(readFileSync(file)) })
})
const server = createServer((req, res) => {
  const file = served.get(req.url ?? "")
  if (file === undefined) return void res.writeHead(404).end()
  res.writeHead(200, { "content-type": file.type }).end(file.body)
})
await new Promise<void>((resolve) => server.listen(0, "127.0.0.1", resolve))
const address = server.address()
const origin = `http://127.0.0.1:${typeof address === "object" && address !== null ? address.port : 0}`

// ---- the browser's processes: this process's descendants ----
const ticksPerSecond = 100
const pageBytes = 4096
const descendants = (): Array<number> => {
  const parents = new Map<number, number>()
  for (const name of readdirSync("/proc")) {
    if (!/^\d+$/.test(name)) continue
    try {
      const stat = readFileSync(`/proc/${name}/stat`, "utf8")
      parents.set(Number(name), Number(stat.slice(stat.lastIndexOf(")") + 2).split(" ")[1]))
    } catch {
      // the process ended meanwhile
    }
  }
  const out: Array<number> = []
  for (const pid of parents.keys()) {
    let at = parents.get(pid)
    // progress: each step moves to the parent; bounded by the process count
    for (let depth = 0; at !== undefined && at > 1 && depth < parents.size; depth++) {
      if (at === process.pid) {
        out.push(pid)
        break
      }
      at = parents.get(at)
    }
  }
  return out
}
const cpuMs = (pids: ReadonlyArray<number>): number => {
  let ticks = 0
  for (const pid of pids) {
    try {
      const stat = readFileSync(`/proc/${pid}/stat`, "utf8")
      const fields = stat.slice(stat.lastIndexOf(")") + 2).split(" ")
      ticks += Number(fields[11]) + Number(fields[12])
    } catch {
      // the process ended meanwhile
    }
  }
  return (ticks * 1000) / ticksPerSecond
}
const rssBytes = (pids: ReadonlyArray<number>): number => {
  let pages = 0
  for (const pid of pids) {
    try {
      pages += Number(readFileSync(`/proc/${pid}/statm`, "utf8").split(" ")[1])
    } catch {
      // the process ended meanwhile
    }
  }
  return pages * pageBytes
}

const median = (xs: ReadonlyArray<number>) => {
  const sorted = [...xs].sort((a, b) => a - b)
  const mid = Math.floor(sorted.length / 2)
  return sorted.length % 2 === 1 ? sorted[mid]! : (sorted[mid - 1]! + sorted[mid]!) / 2
}
const change = (value: number, base: number) => `${value >= base ? "+" : ""}${((value / base - 1) * 100).toFixed(1)}%`

interface PageResult {
  readonly fingerprint: string
  readonly records: number
  readonly openMs: number
  readonly rowsMs: number
  readonly recordsMs: number
  readonly ms: number
  readonly maxGapMs: number
  readonly maxLongTaskMs: number
  readonly heapPeakMB: number
  readonly tasks: Record<string, number>
}
interface Run extends PageResult {
  readonly cpuMs: number
  readonly rssMB: number
}
type PageGlobals = {
  readBench: {
    read: (bytes: Uint8Array, options: Record<string, unknown>) => Promise<PageResult>
  }
  benchFile?: Uint8Array
}

for (const browserName of browsers) {
  // "node" runs the page's own read in this process, so Node reads exactly as the pages do
  const inNode = browserName === "node"
  // another checkout brings its own copy of Effect: two copies in one process slow each other down, so
  // compare checkouts in Node with read-file.ts --tree (one fresh process per read) instead
  if (inNode && variantNames.some((name) => variants[name]!.shim === true || variants[name]!.patches !== undefined || variants[name]!.root !== undefined)) {
    throw new Error("node runs only variants of this checkout without a shim or patches (compare checkouts with read-file.ts --tree)")
  }
  const type = playwright[browserName]
  if (type === undefined && !inNode) throw new Error(`unknown browser ${browserName}`)
  // precise numbers from performance.memory (Chromium quantizes them otherwise)
  const browser = inNode ? undefined : await type!.launch(browserName === "chromium" ? { args: ["--enable-precise-memory-info"] } : {})
  const tabs = new Map<string, Page>()
  for (const name of variantNames) {
    if (browser === undefined) break
    const tab = await browser.newPage()
    await tab.goto(`${origin}/${name}/`)
    await tab.waitForFunction("globalThis.readBench !== undefined")
    tabs.set(name, tab)
  }
  // in Node, each variant's read comes from its own checkout's page
  const nodeReads = new Map<string, PageGlobals["readBench"]["read"]>()
  for (const name of inNode ? variantNames : []) {
    const module = await import(pageOf(variants[name]!.root ?? here)) as PageGlobals["readBench"]
    nodeReads.set(name, module.read)
  }
  const version = browser === undefined ? process.version : browser.version()
  for (const [index, file] of files.entries()) {
    const loadBefore = loadavg()
    for (const tab of tabs.values()) {
      await tab.evaluate(async (path: string) => {
        const g = globalThis as unknown as PageGlobals
        g.benchFile = new Uint8Array(await (await fetch(path)).arrayBuffer())
      }, `/file/${index}`)
    }
    const nodeFile = served.get(`/file/${index}`)!.body as Uint8Array
    const run = async (name: string, hash = false): Promise<Run> => {
      const variant = variants[name]!
      const options = {
        phase,
        hash,
        ...(variant.scheduler === undefined ? {} : { scheduler: variant.scheduler })
      }
      const nodeRead = nodeReads.get(name)
      if (nodeRead !== undefined) {
        const rssStart = process.memoryUsage.rss()
        let rssPeak = rssStart
        const sampler = setInterval(() => {
          rssPeak = Math.max(rssPeak, process.memoryUsage.rss())
        }, 25)
        const cpuStart = process.cpuUsage()
        const result = await nodeRead(nodeFile, options)
        const cpu = process.cpuUsage(cpuStart)
        clearInterval(sampler)
        rssPeak = Math.max(rssPeak, process.memoryUsage.rss())
        return { ...result, cpuMs: (cpu.user + cpu.system) / 1000, rssMB: Math.round((rssPeak - rssStart) / 1048576) }
      }
      const tab = tabs.get(name)!
      await tab.bringToFront()
      const pids = descendants()
      const rssStart = rssBytes(pids)
      let rssPeak = rssStart
      const sampler = setInterval(() => {
        rssPeak = Math.max(rssPeak, rssBytes(pids))
      }, 25)
      const cpuStart = cpuMs(pids)
      const result = await tab.evaluate((o: Record<string, unknown>) => {
        const g = globalThis as unknown as PageGlobals
        return g.readBench.read(g.benchFile!, o)
      }, options)
      const cpu = cpuMs(pids) - cpuStart
      clearInterval(sampler)
      return { ...result, cpuMs: cpu, rssMB: Math.round((rssPeak - rssStart) / 1048576) }
    }
    const checks = new Map<string, Run>()
    for (const name of variantNames) checks.set(name, await run(name, true))
    const runs = new Map<string, Array<Run>>(variantNames.map((name) => [name, []]))
    // progress: k up to rounds
    for (let k = 0; k < rounds; k++) {
      // the order rotates, so no variant always runs first or after the same one
      const order = variantNames.map((_, j) => variantNames[(j + k) % variantNames.length]!)
      for (const name of k % 2 === 0 ? order : order.reverse()) runs.get(name)!.push(await run(name))
    }
    const reference = checks.get(variantNames[0]!)!
    const summary = (list: ReadonlyArray<Run>) => {
      const m = (key: keyof Run) => Math.round(median(list.map((r) => r[key] as number)))
      const t = (key: string) => Math.round(median(list.map((r) => r.tasks[key]!)))
      return {
        ms: m("ms"),
        cpuMs: m("cpuMs"),
        openMs: m("openMs"),
        phaseMs: phase === "records" ? m("recordsMs") : m("rowsMs"),
        rangeMs: `${Math.round(Math.min(...list.map((r) => r.ms)))}-${Math.round(Math.max(...list.map((r) => r.ms)))}`,
        maxGapMs: m("maxGapMs"),
        maxLongTaskMs: m("maxLongTaskMs"),
        heapPeakMB: m("heapPeakMB"),
        rssMB: m("rssMB"),
        tasks: { timeouts: t("timeouts"), zero: t("zeroTimeouts"), zeroLate: t("zeroLate"), zeroWaitMs: t("zeroWaitMs"), messages: t("messages"), immediates: t("immediates") }
      }
    }
    const summaries = Object.fromEntries(variantNames.map((name) => [name, summary(runs.get(name)!)]))
    const base = summaries[variantNames[0]!]!
    console.log(JSON.stringify({
      browser: browserName,
      version,
      file: basename(file),
      phase,
      rounds,
      loadAverage: [loadBefore[0]!.toFixed(1), loadavg()[0]!.toFixed(1)],
      fingerprint: reference.fingerprint,
      ...(phase === "records" ? { records: reference.records } : {}),
      // the hashed check runs agree, and so do the counts and sums of every timed run
      equal: variantNames.every((name) =>
        checks.get(name)!.fingerprint === reference.fingerprint && checks.get(name)!.records === reference.records
      ) && new Set([...runs.values()].flat().map((r) => `${r.fingerprint}|${r.records}`)).size === 1,
      timedFingerprint: runs.get(variantNames[0]!)![0]?.fingerprint,
      ...Object.fromEntries(variantNames.slice(1).map((name) => [`${name}VsBase`, {
        wall: change(summaries[name]!.ms, base.ms),
        cpu: change(summaries[name]!.cpuMs, base.cpuMs)
      }])),
      read: summaries,
      runs: Object.fromEntries([...runs].map(([name, list]) => [name, list.map((r) => [Math.round(r.ms), Math.round(r.cpuMs)])]))
    }))
  }
  await browser?.close()
}
server.close()
