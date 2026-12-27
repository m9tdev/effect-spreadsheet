/**
 * Joins the JavaScript tsc wrote to `dist` into a few files: one per public
 * module (the package's entry points and the modules `index.js` re-exports)
 * plus the chunks they share, under `dist/chunks`. The code is tsc's output,
 * moved into fewer modules; `.d.ts` files stay as tsc wrote them, and the
 * source maps still lead to `src`.
 *
 * Why: Node, Deno and Bun pay a fixed cost per module they load (resolve,
 * read, compile, link), about 0.2 ms each in Node, and the library has over
 * 60 modules, so an app run without a bundler pays it at every start. Each
 * public module stays its own file, so a bundler can still drop the ones an
 * app doesn't import (`"sideEffects": false`).
 *
 * Run: node scripts/bundle-dist.ts (after `tsc -p tsconfig.build.json`; `pnpm build` runs both)
 */
import { existsSync, readdirSync, readFileSync, rmSync, statSync } from "node:fs"
import { join } from "node:path"
import { fileURLToPath } from "node:url"
import { build } from "rolldown"

const root = fileURLToPath(new URL("../", import.meta.url))
const dist = join(root, "dist")

/** The public modules, as tsc wrote them: `src/*.ts` and the per-format entry points. */
const entries = [
  ...readdirSync(join(root, "src")).filter((name) => name.endsWith(".ts")).map((name) => name.slice(0, -3)),
  ...["csv", "xlsx", "xls", "xlsb"].map((format) => `${format}/index`)
]

/** Every file under `dir`. */
const walk = (dir: string, out: Array<string>): Array<string> => {
  for (const name of readdirSync(dir)) {
    const path = join(dir, name)
    if (statSync(path).isDirectory()) walk(path, out)
    else out.push(path)
  }
  return out
}

const isScript = (path: string) => path.endsWith(".js") || path.endsWith(".js.map")
rmSync(join(dist, "chunks"), { recursive: true, force: true })
const tscOutput = walk(dist, []).filter(isScript)

const { output } = await build({
  input: Object.fromEntries(entries.map((name) => [name, join(dist, `${name}.js`)])),
  external: [/^effect(\/|$)/],
  platform: "neutral",
  plugins: [{
    // hand rolldown tsc's source maps, so the joined files map back to src
    name: "tsc-source-maps",
    load(id) {
      if (!id.startsWith(dist) || !id.endsWith(".js")) return null
      const map = `${id}.map`
      return { code: readFileSync(id, "utf8"), map: existsSync(map) ? readFileSync(map, "utf8") : null }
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
