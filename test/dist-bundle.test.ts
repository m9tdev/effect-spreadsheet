/**
 * The built package: `pnpm build` runs tsc, then scripts/bundle-dist.ts
 * joins tsc's modules into one file per public module plus shared chunks.
 * These tests build both into a temporary folder and check that the joined
 * package exports what tsc's modules export, from every entry point in
 * package.json, with the same objects shared between entry points (one
 * error class, not a copy per chunk), that effect, the peer dependency,
 * stays an import rather than being copied in, and that its source maps
 * still lead to the right lines of src.
 */
import { execFileSync } from "node:child_process"
import { cpSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, symlinkSync, writeFileSync } from "node:fs"
import { SourceMap } from "node:module"
import { tmpdir } from "node:os"
import { dirname, join, relative, resolve } from "node:path"
import { fileURLToPath } from "node:url"
import { afterAll, beforeAll, describe, expect, it } from "vitest"

const repo = fileURLToPath(new URL("../", import.meta.url))
const src = join(repo, "src")

// Run in a fresh Node process from the package folder: imports every
// entry point by the package's own name (through package.json `exports`)
// and lists each export and each member of an exported namespace, with its
// type, a function's name and, for objects and functions, the first path it
// was seen at; then reads through each entry point over a limit.
const lister = `
import { readFileSync } from "node:fs"
const pkg = JSON.parse(readFileSync(new URL("./package.json", import.meta.url), "utf8"))
const seen = new Map()
const lines = []
const list = (path, value) => {
  const shared = (typeof value === "object" && value !== null) || typeof value === "function"
  if (shared && !seen.has(value)) seen.set(value, path)
  const name = typeof value === "function" ? " named " + value.name : ""
  lines.push(path + " " + typeof value + name + (shared ? " = " + seen.get(value) : " " + String(value)))
}
const modules = []
for (const subpath of Object.keys(pkg.exports).filter((key) => key !== "./package.json").sort()) {
  const module = await import(pkg.name + subpath.slice(1))
  modules.push([subpath, module])
  for (const name of Object.keys(module).sort()) {
    const value = module[name]
    list(subpath + " " + name, value)
    if (typeof value === "object" && value !== null) {
      for (const member of Object.keys(value).sort()) list(subpath + " " + name + "." + member, value[member])
    }
  }
}
// Each entry point's read fails over a limit: is its error the root's class?
const { Effect } = await import("effect")
const root = modules[0][1]
for (const [subpath, module] of modules) {
  const read = module.read ?? module.Spreadsheet.read
  const error = await Effect.runPromise(Effect.flip(read(new Uint8Array(4), { limits: { maxInputBytes: 1 } })))
  const errors = root.SpreadsheetError
  lines.push(subpath + " read fails: " + error._tag + " " + (error instanceof errors[error._tag]) + " " + errors.isSpreadsheetError(error))
}
console.log(JSON.stringify(lines))
`

let work = ""
/** tsc's output alone, and tsc's output joined by scripts/bundle-dist.ts. */
let plain = ""
let bundled = ""

const files = (dir: string): Array<string> =>
  readdirSync(dir, { recursive: true, encoding: "utf8" }).map((name) => join(dir, name)).sort()
const scripts = (dir: string) => files(join(dir, "dist")).filter((path) => path.endsWith(".js"))
const listExports = (dir: string): Array<string> =>
  JSON.parse(execFileSync(process.execPath, [join(dir, "list.mjs")], { cwd: dir, encoding: "utf8" })) as Array<string>

beforeAll(() => {
  work = mkdtempSync(join(tmpdir(), "dist-bundle-"))
  plain = join(work, "plain")
  bundled = join(work, "bundled")
  mkdirSync(plain)
  execFileSync(join(repo, "node_modules/.bin/tsc"), ["-p", join(repo, "tsconfig.build.json"), "--outDir", join(plain, "dist")], { cwd: repo })
  cpSync(join(repo, "package.json"), join(plain, "package.json"))
  writeFileSync(join(plain, "list.mjs"), lister)
  // effect, the peer dependency, resolves from the repo's node_modules
  symlinkSync(join(repo, "node_modules"), join(plain, "node_modules"))
  cpSync(plain, bundled, { recursive: true })
  execFileSync(process.execPath, [join(repo, "scripts/bundle-dist.ts"), bundled], { cwd: repo, encoding: "utf8" })
}, 120_000)

afterAll(() => {
  if (work !== "") rmSync(work, { recursive: true, force: true })
})

describe("the built package", () => {
  it("exports the same names, types and shared objects from every entry point as tsc's modules", () => {
    const before = listExports(plain)
    expect(before.length).toBeGreaterThan(50)
    expect(listExports(bundled)).toEqual(before)
  })

  it("fails a read from every entry point with an error of the root's own error class", () => {
    const reads = listExports(bundled).filter((line) => line.includes(" read fails: "))
    expect(reads).toEqual([".", "./csv", "./xls", "./xlsb", "./xlsx"].map((subpath) => `${subpath} read fails: LimitExceeded true true`))
  })

  it("keeps only the public modules and the shared chunks, fewer modules than tsc wrote", () => {
    const joined = scripts(bundled).map((path) => relative(join(bundled, "dist"), path))
    const tsc = scripts(plain).map((path) => relative(join(plain, "dist"), path))
    for (const path of joined) expect(path.startsWith("chunks/") || tsc.includes(path)).toBe(true)
    expect(joined.filter((path) => path.startsWith("internal/"))).toEqual([])
    expect(joined.length * 2).toBeLessThan(tsc.length)
  })

  it("leaves effect out of the joined files: they import the same effect modules as tsc's", () => {
    // every module the files import or re-export by a bare name (not a
    // relative path), in statements that start a line (unlike the examples
    // in doc comments)
    const bare = (dir: string) => {
      const names = new Set<string>()
      for (const path of scripts(dir)) {
        const code = readFileSync(path, "utf8")
        for (const match of code.matchAll(/^(?:import|export)\b[^;]*?\bfrom\s*["']([^"'.][^"']*)["']|^import\s*["']([^"'.][^"']*)["']/gm)) {
          names.add(match[1] ?? match[2]!)
        }
      }
      return [...names].sort()
    }
    const before = bare(plain)
    expect(before).toContain("effect")
    expect(before.every((name) => name === "effect" || name.startsWith("effect/"))).toBe(true)
    expect(bare(bundled)).toEqual(before)
  })

  it("maps each top-level declaration of the joined files back to its line in src", () => {
    let checked = 0
    for (const path of scripts(bundled)) {
      const code = readFileSync(path, "utf8")
      // top-level declarations (they start a line, unlike words in comments)
      // but not the bundler's own helpers and namespace objects (`__export`, `Cell_exports`)
      const declarations = [...code.matchAll(/^(?:async )?(?:const|let|var|function\*?|class) ([A-Za-z_$][\w$]*)/gm)]
        .filter((match) => !/^__|_exports$/.test(match[1]!))
      if (declarations.length === 0) continue
      expect(code).toContain(`//# sourceMappingURL=${path.slice(dirname(path).length + 1)}.map`)
      const map = new SourceMap(JSON.parse(readFileSync(`${path}.map`, "utf8")))
      for (const match of declarations) {
        const before = code.slice(0, match.index + match[0].length - match[1]!.length).split("\n")
        const entry = map.findEntry(before.length - 1, before.at(-1)!.length)
        expect("originalSource" in entry, `${path}: ${match[1]}`).toBe(true)
        if (!("originalSource" in entry)) continue
        const original = resolve(dirname(path), entry.originalSource)
        expect(original.startsWith(src + "/") && original.endsWith(".ts"), `${match[1]} maps to ${original}`).toBe(true)
        // the bundler renames a clashing name with a `$1`-style suffix
        const name = match[1]!.replace(/\$\d+$/, "")
        expect(readFileSync(original, "utf8").split("\n")[entry.originalLine], `${match[1]} in ${original}`).toContain(name)
        checked++
      }
    }
    expect(checked).toBeGreaterThan(100)
  })
})
