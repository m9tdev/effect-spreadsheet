/**
 * Joins the JavaScript tsc wrote to `dist` into a few files: one per public
 * module (each entry point in package.json's `exports`, and each top-level
 * module such as `Cell.js` that `index.js` re-exports) plus the chunks they
 * share, under `dist/chunks`. The code is tsc's output, moved into fewer
 * modules; `.d.ts` files stay as tsc wrote them, and the source maps still
 * lead to `src`.
 *
 * Why: Node, Deno and Bun pay a fixed cost per module they load (resolve,
 * read, compile, link), about 0.16 ms each in Node, and tsc writes over 60
 * modules, so an app run without a bundler pays it at every start. Each
 * public module stays its own file, so a bundler can still drop the ones an
 * app doesn't import (`"sideEffects": false`).
 *
 * The output depends only on tsc's output: the same input gives the same
 * files, names and hashes. Any bundler warning (a missing export, a
 * circular import) fails the build.
 *
 * Run: node scripts/bundle-dist.ts [package dir, default: this repo]
 *      after `tsc -p tsconfig.build.json`; `pnpm build` runs both. It reads
 *      tsc's files, so run tsc again before running it a second time
 *      (on its own output it stops with an error).
 */
import { readdirSync, readFileSync, rmSync, statSync } from "node:fs"
import { join, relative, resolve } from "node:path"
import { fileURLToPath } from "node:url"
import { build } from "rolldown"

const root = resolve(process.argv[2] ?? fileURLToPath(new URL("../", import.meta.url)))
const dist = join(root, "dist")
const chunks = join(dist, "chunks")

/** Every file under `dir`. */
const walk = (dir: string, out: Array<string>): Array<string> => {
  for (const name of readdirSync(dir)) {
    const path = join(dir, name)
    if (statSync(path).isDirectory()) walk(path, out)
    else out.push(path)
  }
  return out
}

type Exports = Record<string, string | { readonly default?: string }>
const exports = (JSON.parse(readFileSync(join(root, "package.json"), "utf8")) as { exports: Exports }).exports
/** The public modules, by their path under `dist` without `.js`. */
const entries = new Set([
  ...readdirSync(dist).filter((name) => name.endsWith(".js")).map((name) => name.slice(0, -3)),
  ...Object.values(exports).flatMap((target) => {
    const path = typeof target === "string" ? target : target.default
    return path?.endsWith(".js") ? [relative(dist, join(root, path)).slice(0, -3)] : []
  })
])

const isScript = (path: string) => path.endsWith(".js") || path.endsWith(".js.map")
rmSync(chunks, { recursive: true, force: true })
const tscOutput = walk(dist, []).filter(isScript)

const { output } = await build({
  cwd: root,
  input: Object.fromEntries([...entries].sort().map((name) => [name, join(dist, `${name}.js`)])),
  external: [/^effect(\/|$)/],
  platform: "neutral",
  onLog(level, log, handle) {
    if (level === "warn") throw new Error(`rolldown: ${log.message}`)
    handle(level, log)
  },
  plugins: [{
    // hand rolldown tsc's source maps, so the joined files map back to src
    name: "tsc-source-maps",
    load(id) {
      if (!id.startsWith(dist) || !id.endsWith(".js")) return null
      return { code: readFileSync(id, "utf8"), map: readFileSync(`${id}.map`, "utf8") }
    }
  }],
  output: {
    dir: dist,
    format: "esm",
    sourcemap: true,
    entryFileNames: "[name].js",
    chunkFileNames: "chunks/[name]-[hash].js"
  }
})

// tsc's files that are not also an output of the bundle
const written = new Set(output.flatMap((file) => [join(dist, file.fileName), join(dist, `${file.fileName}.map`)]))
for (const path of tscOutput) if (!written.has(path)) rmSync(path)
const modules = output.filter((file) => file.type === "chunk").length
console.log(`dist: ${modules} JavaScript modules (tsc wrote ${tscOutput.filter((path) => path.endsWith(".js")).length})`)
