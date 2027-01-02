import { describe, expect, it } from "vitest"
import { clearCompiled, compiledCount, MAX_COMPILED, MAX_STEPS, parsePath, rulesHandler, type XmlRule, type XmlRules } from "../src/internal/xml/rules.ts"
import { XmlTokenizer } from "../src/internal/xml/tokenizer.ts"
import { LimitExceeded, MalformedFile, type SpreadsheetError } from "../src/SpreadsheetError.ts"
import * as SpreadsheetLimits from "../src/SpreadsheetLimits.ts"

const malformed = (reason: string) => new MalformedFile({ format: "xml", reason })

/** Tokenizes `xml` with `rules` (each `on` path logging its opens and closes); the log and the error. */
const run = (
  xml: string,
  paths: ReadonlyArray<string>,
  options: {
    forbid?: Record<string, string>
    skip?: ReadonlyArray<string>
    opaque?: ReadonlyArray<string>
    rule?: (path: string, log: Array<string>) => XmlRule
  } = {}
): { log: Array<string>; error: SpreadsheetError | undefined } => {
  const log: Array<string> = []
  const on: Record<string, XmlRule> = {}
  for (const path of paths) {
    on[path] = options.rule?.(path, log) ?? {
      open: (attributes) => {
        log.push(`open ${path} ${attributes.map(([k, v]) => `${k}=${v}`).join(",")}`.trimEnd())
      },
      close: (text) => {
        log.push(`close ${path}${text === undefined ? "" : ` "${text}"`}`)
      }
    }
  }
  const rules: XmlRules = {
    on,
    malformed,
    ...(options.forbid === undefined ? {} : { forbid: options.forbid }),
    ...(options.skip === undefined ? {} : { skip: options.skip }),
    ...(options.opaque === undefined ? {} : { opaque: options.opaque })
  }
  const tokenizer = new XmlTokenizer(rulesHandler(rules), SpreadsheetLimits.defaults)
  const error = tokenizer.feed(xml) ?? tokenizer.end()
  return { log, error }
}

describe("xml path rules: paths", () => {
  it("splits a path into local names after / (a child) or // (any depth)", () => {
    expect(parsePath("//a/b//c")).toEqual([["a", true], ["b", false], ["c", true]])
    expect(parsePath("/root")).toEqual([["root", false]])
  })

  it("a path that doesn't start with a slash, has an empty step or a prefixed name, or is empty, is a programming error", () => {
    for (const bad of ["a", "ab", "//a/", "//a///b", "/", "//", "", "//x:a", "a//b"]) expect(() => parsePath(bad), bad).toThrow(/XML path/)
  })

  it(`the rules may have at most ${MAX_STEPS} steps in all`, () => {
    const on = (steps: number): Record<string, XmlRule> => ({ [Array.from({ length: steps }, (_, k) => `/e${k}`).join("")]: {} })
    expect(() => rulesHandler({ on: on(MAX_STEPS), malformed })).not.toThrow()
    expect(() => rulesHandler({ on: on(MAX_STEPS + 1), malformed })).toThrow(/more than 30/)
    // forbid and skip paths count too
    expect(() => rulesHandler({ on: on(MAX_STEPS), forbid: { "//x": "x" }, malformed })).toThrow(/more than 30 path steps/)
    expect(() => rulesHandler({ on: on(MAX_STEPS), skip: ["//x"], malformed })).toThrow(/more than 30 path steps/)
    expect(() => rulesHandler({ on: on(MAX_STEPS), opaque: ["//x"], malformed })).toThrow(/more than 30 path steps/)
    // paths that start alike share their steps
    expect(() => rulesHandler({ on: { ...on(MAX_STEPS), "/e0": {}, "/e0/e1": {} }, malformed })).not.toThrow()
  })

  it(`the rules may have at most ${MAX_STEPS} paths in all, even on fewer steps`, () => {
    const paths = Array.from({ length: 10 }, (_, k) => `//p${k}`)
    const on = Object.fromEntries(paths.map((p) => [p, {}]))
    const forbid = Object.fromEntries(paths.map((p) => [p, "x"]))
    expect(() => rulesHandler({ on, forbid, skip: paths, malformed })).not.toThrow()
    expect(() => rulesHandler({ on: { ...on, "//p10": {} }, forbid, skip: paths, malformed })).toThrow(/more than 30 paths/)
    expect(() => rulesHandler({ on, forbid, skip: paths.slice(1), opaque: ["//p0"], malformed })).not.toThrow()
    expect(() => rulesHandler({ on, forbid, skip: paths, opaque: ["//p0"], malformed })).toThrow(/more than 30 paths/)
  })
})

describe("xml path rules: matching", () => {
  it("/name: the root element, or a child of the step before; never deeper", () => {
    const { log } = run(`<a><b/><x><b/></x><a><b/></a></a>`, ["/a", "/a/b"])
    expect(log).toEqual(["open /a", "open /a/b", "close /a/b", "close /a"])
  })

  it("//name: any element, the root included, or a descendant at any depth of the step before", () => {
    const { log } = run(`<a><b/><x><b/></x></a>`, ["//a", "//b", "//a//b"])
    expect(log).toEqual([
      "open //a",
      "open //b",
      "open //a//b",
      "close //b",
      "close //a//b",
      "open //b",
      "open //a//b",
      "close //b",
      "close //a//b",
      "close //a"
    ])
    expect(run(`<b/>`, ["//b", "//a//b"]).log).toEqual(["open //b", "close //b"])
  })

  it("names are local names: a prefix in the document doesn't matter", () => {
    expect(run(`<x:a xmlns:x="u"><y:b/></x:a>`, ["/a/b"]).log).toEqual(["open /a/b", "close /a/b"])
  })

  it("descendant steps match below any wrapper, child steps only right under their parent", () => {
    const xml = `<r><list><w><item n="1"/></w><item n="2"/></list><item n="3"/></r>`
    expect(run(xml, ["//list//item"]).log.filter((l) => l.startsWith("open"))).toEqual(["open //list//item n=1", "open //list//item n=2"])
    expect(run(xml, ["//list/item"]).log.filter((l) => l.startsWith("open"))).toEqual(["open //list/item n=2"])
    expect(run(xml, ["/r/item"]).log.filter((l) => l.startsWith("open"))).toEqual(["open /r/item n=3"])
  })

  it("an element nested in one of its own kind matches again, and the outer one still matches after it", () => {
    const xml = `<r><l><i n="1"/><l><i n="2"/></l><i n="3"/></l></r>`
    expect(run(xml, ["//l//i"]).log.filter((l) => l.startsWith("open"))).toEqual(["open //l//i n=1", "open //l//i n=2", "open //l//i n=3"])
    // a step that matched once is still there for the deeper elements
    expect(run(`<a><a><b/></a></a>`, ["//a/b"]).log).toEqual(["open //a/b", "close //a/b"])
  })

  it("an element matching several paths: their opens in the order the paths are given, then their closes in the same order", () => {
    const { log } = run(`<a><b>t</b></a>`, ["//b", "/a/b", "//a//b"])
    expect(log).toEqual(["open //b", "open /a/b", "open //a//b", "close //b", "close /a/b", "close //a//b"])
  })

  it("siblings with the same name at the same depth match by their own parent", () => {
    const xml = `<a><m><i n="1"/><i n="2"/></m><l><i n="3"/><i n="4"/></l><m><i n="5"/></m></a>`
    expect(run(xml, ["/a/l/i"]).log.filter((l) => l.startsWith("open"))).toEqual(["open /a/l/i n=3", "open /a/l/i n=4"])
  })

  it("a / step and a // step with the same name after the same step stay apart", () => {
    expect(run(`<a><x><b/></x><b/></a>`, ["/a/b", "/a//b"]).log).toEqual([
      "open /a//b",
      "close /a//b",
      "open /a/b",
      "open /a//b",
      "close /a/b",
      "close /a//b"
    ])
  })

  it("names of the same length and first character are told apart, in a run of siblings too", () => {
    const xml = `<a><ab n="1"/><ab n="2"/><ac n="3"/><ab n="4"/></a>`
    expect(run(xml, ["/a/ab"]).log.filter((l) => l.startsWith("open"))).toEqual(["open /a/ab n=1", "open /a/ab n=2", "open /a/ab n=4"])
    expect(run(xml, ["/a/ac"]).log.filter((l) => l.startsWith("open"))).toEqual(["open /a/ac n=3"])
  })

  it("a rule without open or close is fine", () => {
    expect(run(`<a><b/></a>`, ["//b"], { rule: () => ({}) })).toEqual({ log: [], error: undefined })
  })
})

describe("xml path rules: forbid", () => {
  it("an element on a forbidden path is MalformedFile with that path's reason, before any open", () => {
    const { log, error } = run(`<a><b/><b><b/></b></a>`, ["//b"], { forbid: { "//x": "an x", "//b//b": "a b in a b" } })
    expect(error).toMatchObject({ _tag: "MalformedFile", reason: "a b in a b" })
    expect(log).toEqual(["open //b", "close //b", "open //b"])
  })

  it("the first forbidden path an element matches gives the reason", () => {
    const forbid = { "//a//b": "first", "//b": "second" }
    expect(run(`<a><b/></a>`, [], { forbid }).error).toMatchObject({ reason: "first" })
    expect(run(`<b/>`, [], { forbid }).error).toMatchObject({ reason: "second" })
  })

  it("an element only near a forbidden path is fine", () => {
    expect(run(`<a><c><b/></c></a>`, ["//b"], { forbid: { "/a/b": "no" } }).error).toBeUndefined()
  })
})

describe("xml path rules: what the rules ask of the tokenizer", () => {
  it("the element's collected text comes to close; a rule's error stops tokenizing", () => {
    const rule = (path: string, log: Array<string>): XmlRule =>
      path === "//t"
        ? { open: (_, element) => element.collect(), close: (text) => void log.push(`t "${text}"`) }
        : { open: () => new LimitExceeded({ limit: "maxSheets", max: 0, actual: 1 }) }
    expect(run(`<a><t>x<u>y</u>z</t></a>`, ["//t"], { rule })).toEqual({ log: [`t "xyz"`], error: undefined })
    const { log, error } = run(`<a><t>x</t><stop/><t>never</t></a>`, ["//t", "//stop"], { rule })
    expect(log).toEqual([`t "x"`])
    expect(error).toMatchObject({ _tag: "LimitExceeded" })
  })

  it("an open's error: the element's later rules don't open; a close's error stops tokenizing too", () => {
    const stop = new LimitExceeded({ limit: "maxSheets", max: 0, actual: 1 })
    const opens = run(`<a><b/></a>`, ["//b", "/a/b"], {
      rule: (path, log) => ({ open: () => (log.push(`open ${path}`), path === "//b" ? stop : undefined) })
    })
    expect(opens).toEqual({ log: ["open //b"], error: stop })
    const closes = run(`<a><b/><b/></a>`, ["//b", "/a/b"], {
      rule: (path, log) => ({ close: () => (log.push(`close ${path}`), path === "//b" ? stop : undefined) })
    })
    expect(closes).toEqual({ log: ["close //b"], error: stop })
  })

  it("a skipped element: no rules for it, inside it, nor at its end tag; the rules go on after it", () => {
    const { log, error } = run(`<a><s><b/><b><c/></b></s><b/></a>`, ["//s", "//b", "//b/c"], { skip: ["//s"], forbid: { "//s//c": "c in s" } })
    expect(error).toBeUndefined()
    expect(log).toEqual(["open //b", "close //b"])
    // the matching below and after it isn't thrown off
    expect(run(`<a><s><x/></s><x/><b><s/><x/></b></a>`, ["/a/x", "//b/x"], { skip: ["/a/s", "//b/s"] }).log)
      .toEqual(["open /a/x", "close /a/x", "open //b/x", "close //b/x"])
  })

  it("a forbidden path wins over a skip path", () => {
    expect(run(`<a><s/></a>`, [], { skip: ["//s"], forbid: { "//a/s": "no s" } }).error).toMatchObject({ reason: "no s" })
  })

  it("left-out text: the events still come, and a <t> inside asks for its text in vain", () => {
    const rule = (path: string, log: Array<string>): XmlRule =>
      path === "//o"
        ? { open: (_, element) => element.omitText() }
        : { open: (_, element) => element.collect(), close: (text) => void log.push(`t ${String(text)}`) }
    expect(run(`<a><t>1</t><o><t>2</t></o></a>`, ["//o", "//t"], { rule }).log).toEqual(["t 1", "t undefined"])
  })
})

describe("xml path rules: an open that skips", () => {
  it(`"skip": no later opens, nothing inside it, no closes; the rules go on after it`, () => {
    const rule = (path: string, log: Array<string>): XmlRule => ({
      open: (attributes) => {
        log.push(`open ${path} ${attributes.map(([k, v]) => `${k}=${v}`).join(",")}`.trimEnd())
        return path === "//b" && attributes.length > 0 ? "skip" : undefined
      },
      close: () => void log.push(`close ${path}`)
    })
    const { error, log } = run(`<a><b n="1"><b/><i/></b><b><i/></b></a>`, ["//b", "/a/b", "//i"], { rule, forbid: { "//b//b": "b in b" } })
    expect(error).toBeUndefined()
    expect(log).toEqual(["open //b n=1", "open //b", "open /a/b", "open //i", "close //i", "close //b", "close /a/b"])
  })

  it("a skipped element's text is left out of an enclosing element's collected text", () => {
    const rule = (path: string, log: Array<string>): XmlRule =>
      path === "//t"
        ? { open: (_, element) => element.collect(), close: (text) => void log.push(`t "${String(text)}"`) }
        : { open: () => "skip" }
    expect(run(`<a><t>x<s>y</s>z</t></a>`, ["//t", "//s"], { rule }).log).toEqual([`t "xz"`])
  })
})

describe("xml path rules: opaque elements", () => {
  it("the // steps from above don't reach inside an opaque element, its own paths do", () => {
    const xml = `<r><x n="1"/><o><x n="2"/><v><x n="3"/></v><w><v n="4"/></w></o><x n="5"/></r>`
    const opens = (paths: ReadonlyArray<string>, opaque: ReadonlyArray<string>) =>
      run(xml, paths, { opaque }).log.filter((l) => l.startsWith("open"))
    expect(opens(["//x", "//o/v", "//o//v"], ["//o"])).toEqual(["open //x n=1", "open //o/v", "open //o//v", "open //o//v n=4", "open //x n=5"])
    // not opaque: the same elements are reached from above
    expect(opens(["//x"], [])).toEqual(["open //x n=1", "open //x n=2", "open //x n=3", "open //x n=5"])
    // a path that ends at the opaque element and one through it
    expect(opens(["//o", "//o/x"], ["//o"])).toEqual(["open //o", "open //o/x n=2"])
  })

  it("a forbidden path from above doesn't reach inside it; one through it does", () => {
    expect(run(`<r><o><r/></o></r>`, [], { opaque: ["//o"], forbid: { "//r//r": "r in r" } }).error).toBeUndefined()
    expect(run(`<r><r/></r>`, [], { opaque: ["//o"], forbid: { "//r//r": "r in r" } }).error).toMatchObject({ reason: "r in r" })
    expect(run(`<r><o><x><r/></x></o></r>`, [], { opaque: ["//o"], forbid: { "//o//r": "r in o" } }).error).toMatchObject({ reason: "r in o" })
  })

  it("what can match nothing inside it is skipped whole, its text left out; what still can is not", () => {
    const rule = (path: string, log: Array<string>): XmlRule =>
      path === "//o"
        ? { open: (_, element) => element.collect(), close: (text) => void log.push(`o "${String(text)}"`) }
        : { open: () => void log.push(`open ${path}`) }
    // <x> is skipped (its text too), <w> is kept: a path through the opaque element goes on below it
    expect(run(`<r><o>a<x>b<t/></x>c<w>d<t/></w>e</o></r>`, ["//o", "//o/w/t"], { opaque: ["//o"], rule }).log)
      .toEqual(["open //o/w/t", `o "acde"`])
    // an opaque element inside an opaque one
    expect(run(`<r><o>a<o>b<x>c</x></o>d</o></r>`, ["//o", "//o/o"], { opaque: ["//o", "//o/o"], rule }).log)
      .toEqual(["open //o/o", `o "abd"`])
    // a forbidden element in a skipped subtree isn't seen
    expect(run(`<r><o><x><f/></x></o></r>`, [], { opaque: ["//o"], forbid: { "//o/f": "f" } }).error).toBeUndefined()
  })

  it("the same element name in and out of an opaque element at one depth: each matches by its own parent", () => {
    const xml = `<r><o><x n="1"/><x n="2"/></o><p><x n="3"/><x n="4"/></p><o><x n="5"/></o><p><x n="6"/></p></r>`
    expect(run(xml, ["//x"], { opaque: ["//o"] }).log.filter((l) => l.startsWith("open"))).toEqual(["open //x n=3", "open //x n=4", "open //x n=6"])
  })

  it("opaque and skip paths together: each does its own", () => {
    const { log } = run(`<r><o><x n="1"/></o><s><x n="2"/></s><x n="3"/></r>`, ["//x"], { skip: ["//s"], opaque: ["//o"], forbid: { "//f": "f" } })
    expect(log.filter((l) => l.startsWith("open"))).toEqual(["open //x n=3"])
  })

  it("outside any opaque element, what can match nothing is still read", () => {
    const rule = (path: string, log: Array<string>): XmlRule => ({
      open: (_, element) => element.collect(),
      close: (text) => void log.push(`${path} "${String(text)}"`)
    })
    expect(run(`<a><b>x<y>z</y></b></a>`, ["/a/b"], { rule }).log).toEqual([`/a/b "xz"`])
  })
})

describe("xml path rules: mc:AlternateContent", () => {
  const X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
  const X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
  const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  const STRICT = "http://purl.oclc.org/ooxml/spreadsheetml/main"
  /** The `n` of each `<i>` read, in a document that binds m, s, p and q to namespaces known here, and u and w to others. */
  const read = (content: string): string => {
    const { log, error } = run(
      `<r xmlns="${MAIN}" xmlns:m="${MAIN}" xmlns:s="${STRICT}" xmlns:p="${X14}" xmlns:q="${X15}" xmlns:u="urn:u" xmlns:w="urn:w">${content}</r>`,
      ["//i"],
      { rule: (_, log) => ({ open: (attributes) => void log.push(attributes[0]![1]) }) }
    )
    expect(error, content).toBeUndefined()
    return log.join("")
  }
  const ac = (...branches: ReadonlyArray<string>) => `<mc:AlternateContent>${branches.join("")}</mc:AlternateContent>`
  const choice = (requires: string, content: string) => `<mc:Choice Requires="${requires}">${content}</mc:Choice>`
  const fallback = (content: string) => `<mc:Fallback>${content}</mc:Fallback>`
  const i = (n: number) => `<i n="${n}"/>`

  it("the first Choice whose namespaces are all known, else the Fallback, else nothing", () => {
    const cases: ReadonlyArray<readonly [content: string, read: string]> = [
      [ac(choice("p", i(1)), fallback(i(2))), "1"],
      [ac(choice("q", i(1)), fallback(i(2))), "1"],
      [ac(choice("m", i(1)), fallback(i(2))), "1"],
      [ac(choice("s", i(1)), fallback(i(2))), "1"],
      [ac(choice("u", i(1)), fallback(i(2))), "2"],
      // several Choices: the first known one, and only that one
      [ac(choice("u", i(1)), choice("p", i(2)), choice("q", i(3)), fallback(i(4))), "2"],
      [ac(choice("u", i(1)), choice("w", i(2)), fallback(i(3))), "3"],
      // every namespace it names has to be known
      [ac(choice(" p  q ", i(1)), fallback(i(2))), "1"],
      // (a tab written as a reference stays a tab, and separates them too)
      [ac(choice("p&#9;q", i(1)), fallback(i(2))), "1"],
      [ac(choice("p u", i(1)), fallback(i(2))), "2"],
      [ac(choice("u p", i(1)), fallback(i(2))), "2"],
      // a prefix that isn't bound is not known, whatever it is called
      [ac(choice("x14", i(1)), fallback(i(2))), "2"],
      // without a Fallback
      [ac(choice("p", i(1))), "1"],
      [ac(choice("u", i(1))), ""],
      // a Choice that requires nothing
      [ac(`<mc:Choice>${i(1)}</mc:Choice>`, fallback(i(2))), "1"],
      // a self-closing branch is a branch: read, it gives nothing; not read, it changes nothing
      [ac(`<mc:Choice Requires="p"/>`, fallback(i(1))), ""],
      [ac(`<mc:Choice Requires="u"/>`, fallback(i(1))), "1"],
      [ac(choice("u", i(1)), `<mc:Fallback/>`), ""],
      ["<mc:AlternateContent/>" + i(1), "1"]
    ]
    for (const [content, expected] of cases) {
      expect(read(content), content).toBe(expected)
      // and what is around it is read all the same
      expect(read(i(8) + content + i(9)), content).toBe(`8${expected}9`)
    }
  })

  it("nested: each one is decided on its own, and the outer one goes on after it", () => {
    const inner = (known: number, other: number) => ac(choice("p", i(known)), fallback(i(other)))
    expect(read(ac(choice("p", inner(1, 2) + i(3)), fallback(i(4))))).toBe("13")
    expect(read(ac(choice("u", inner(1, 2)), fallback(`<x>${inner(3, 4)}</x>${ac(choice("u", i(5)), fallback(i(6)))}`)))).toBe("36")
    expect(read(ac(choice("u", inner(1, 2)), choice("p", i(3)), fallback(inner(4, 5))))).toBe("3")
  })

  it("a Choice or a Fallback that isn't a child of an AlternateContent is an element like any other", () => {
    expect(read(choice("u", i(1)) + fallback(i(2)))).toBe("12")
    expect(read(ac(choice("p", `${choice("u", i(1))}<x>${fallback(i(2))}</x>`)))).toBe("12")
    // nor next to one that has ended, whose branch bound a prefix
    expect(read(`${ac(`<mc:Fallback xmlns:n="${X14}">${i(1)}</mc:Fallback>`)}<x>${choice("u", i(2))}</x>`)).toBe("12")
  })

  it("prefixes: any for the elements; those in Requires by the namespace bound where the Choice is", () => {
    expect(read(`<AlternateContent><z:Choice Requires="u">${i(1)}</z:Choice><Fallback>${i(2)}</Fallback></AlternateContent>`)).toBe("2")
    // bound on the Choice itself, on the AlternateContent, or on an element around it: the nearest one counts
    expect(read(ac(`<mc:Choice Requires="n" xmlns:n="${X14}">${i(1)}</mc:Choice>`, fallback(i(2))))).toBe("1")
    expect(read(`<mc:AlternateContent xmlns:u="${X14}">${choice("u", i(1))}${fallback(i(2))}</mc:AlternateContent>`)).toBe("1")
    // only xmlns:u binds u
    expect(read(`<x xlink:u="${X14}">${ac(choice("u", i(1)), fallback(i(2)))}</x>`)).toBe("2")
    expect(read(`<x xmlns:p="urn:p"><y>${ac(choice("p", i(1)), fallback(i(2)))}</y></x>`)).toBe("2")
    expect(read(`<x xmlns:p="urn:p"><y xmlns:p="${X15}">${ac(choice("p", i(1)), fallback(i(2)))}</y></x>`)).toBe("1")
  })

  it("a prefix is bound only up to its element's end, skipped or not", () => {
    const known = ac(choice("p", i(1)), fallback(i(2)))
    const other = ac(choice("n", i(1)), fallback(i(2)))
    expect(read(`<x xmlns:p="urn:p" xmlns:n="${X14}"><y/></x><x xmlns:p="urn:p" xmlns:n="${X14}"/>${known}${other}`)).toBe("12")
    // with an AlternateContent, or another binding, ending inside that element first
    expect(read(`<x xmlns:p="urn:p">${known}</x>${known}`)).toBe("21")
    expect(read(`<x xmlns:p="urn:p"><y xmlns:n="${X14}"/></x>${known}${other}`)).toBe("12")
    // on a branch that isn't read
    expect(read(ac(`<mc:Choice Requires="u" xmlns:n="${X14}" xmlns:p="urn:p"/>`, fallback(known + other)))).toBe("12")
    // on an element its rule skips
    const rule = (path: string, log: Array<string>): XmlRule => ({
      open: (attributes) => {
        if (path === "//s") return "skip"
        log.push(attributes[0]![1])
        return undefined
      }
    })
    const skipped = `<r><s xmlns:n="${X14}"><i n="0"/></s>${other}</r>`
    expect(run(skipped, ["//i", "//s"], { rule })).toEqual({ log: ["2"], error: undefined })
    // on an element on a skip path
    expect(run(skipped, ["//i"], { rule, skip: ["//s"] })).toEqual({ log: ["2"], error: undefined })
    // on an element skipped inside an opaque one
    expect(run(`<r><o><x xmlns:n="${X14}"/></o>${other}</r>`, ["//i", "//o/i"], { rule, opaque: ["//o"] })).toEqual({ log: ["2"], error: undefined })
  })

  it("a forbidden element in a branch that isn't read is not an error; in the one read it is", () => {
    const bad = "<bad/>"
    const forbid = { "//bad": "bad" }
    expect(run(`<r>${ac(choice("u", bad), fallback(""))}</r>`, [], { forbid }).error).toBeUndefined()
    expect(run(`<r>${ac(choice("u", ""), fallback(bad))}</r>`, [], { forbid }).error).toMatchObject({ reason: "bad" })
  })

  it("the text of a branch that isn't read is left out of an enclosing element's text", () => {
    const rule = (_: string, log: Array<string>): XmlRule => ({
      open: (_, element) => element.collect(),
      close: (text) => void log.push(String(text))
    })
    expect(run(`<r><t>a${ac(choice("u", "b"), fallback("c"))}d</t></r>`, ["//t"], { rule }).log).toEqual(["acd"])
  })

  it("inside an opaque element: one branch, for the paths that go through it", () => {
    const { log } = run(`<r><o>${ac(choice("u", i(1)), fallback(i(2)))}</o></r>`, ["//o//i"], {
      opaque: ["//o"],
      rule: (_, log) => ({ open: (attributes) => void log.push(attributes[0]![1]) })
    })
    expect(log).toEqual(["2"])
  })
})

describe("xml path rules: tables shared between handlers", () => {
  /** A handler for `rules`' `on` paths that logs each open (with `tag`), and the tokenizer that feeds it. */
  const logging = (tag: string, paths: ReadonlyArray<string>, log: Array<string>, extra: Partial<XmlRules> = {}) => {
    const on: Record<string, XmlRule> = {}
    for (const path of paths) on[path] = { open: () => void log.push(`${tag} ${path}`) }
    return new XmlTokenizer(rulesHandler({ ...extra, on, malformed }), SpreadsheetLimits.defaults)
  }
  const doc = "<r><a><b/></a><b/><c><a/></c></r>"

  it("rule sets read one after the other each match only their own paths, also when they have as many paths and steps", () => {
    const log: Array<string> = []
    // the same number of paths and steps, the same first step: only the names differ
    for (const [tag, paths] of [["one", ["//a", "//a/b"]], ["two", ["//c", "//c/a"]], ["one", ["//a", "//a/b"]]] as const) {
      const tokenizer = logging(tag, paths, log)
      expect(tokenizer.feed(doc) ?? tokenizer.end()).toBeUndefined()
    }
    expect(log).toEqual(["one //a", "one //a/b", "one //a", "two //c", "two //c/a", "one //a", "one //a/b", "one //a"])
  })

  it("the same paths in another order are other rules: each path keeps its own rule", () => {
    const log: Array<string> = []
    for (const [tag, paths] of [["ab", ["//a", "//b"]], ["ba", ["//b", "//a"]]] as const) {
      const on: Record<string, XmlRule> = {}
      for (const path of paths) on[path] = { open: () => void log.push(`${tag}: ${path}`) }
      const tokenizer = new XmlTokenizer(rulesHandler({ on, malformed }), SpreadsheetLimits.defaults)
      expect(tokenizer.feed("<r><a/><b/></r>") ?? tokenizer.end()).toBeUndefined()
    }
    expect(log).toEqual(["ab: //a", "ab: //b", "ba: //a", "ba: //b"])
  })

  it("the same paths in other groups keep their own meaning: skipped in one rule set, read in the other", () => {
    const log: Array<string> = []
    // both lists are ["//a", "//b"]: as a skip and an `on` path, then as two `on` paths
    const skipping = logging("skip", ["//b"], log, { skip: ["//a"] })
    expect(skipping.feed(doc) ?? skipping.end()).toBeUndefined()
    const reading = logging("read", ["//a", "//b"], log)
    expect(reading.feed(doc) ?? reading.end()).toBeUndefined()
    // the <b> inside the skipped <a> isn't matched by the first set
    expect(log).toEqual(["skip //b", "read //a", "read //b", "read //b", "read //a"])
  })

  it("two parts read at once with the same rules keep their own place in the document", () => {
    const log: Array<string> = []
    const first = logging("first", ["//a", "//a/b", "//c"], log)
    const second = logging("second", ["//a", "//a/b", "//c"], log)
    // piece by piece, in turns: one is deep in an <a> while the other is in a <c>
    const one = ["<r><a>", "<b/>", "</a><c>", "</c></r>"]
    const two = ["<r><c>", "<a><b/>", "</a></c><a>", "<b/></a></r>"]
    // progress: k up to the pieces
    for (let k = 0; k < one.length; k++) {
      expect(first.feed(one[k]!)).toBeUndefined()
      expect(second.feed(two[k]!)).toBeUndefined()
    }
    expect(first.end()).toBeUndefined()
    expect(second.end()).toBeUndefined()
    expect(log.filter((line) => line.startsWith("first"))).toEqual(["first //a", "first //a/b", "first //c"])
    // in the second, the <b> is in an <a> inside the <c>: //a/b matches there too
    expect(log.filter((line) => line.startsWith("second"))).toEqual(["second //c", "second //a", "second //a/b", "second //a", "second //a/b"])
  })

  it("two parts read at once keep their own memo of the last element at each depth", () => {
    const log: Array<string> = []
    const first = logging("first", ["//a/b"], log)
    const second = logging("second", ["//a/b"], log)
    // the first sees a <b> in a <c> (no match), the second then enters an <x>
    // in an <a> at the same depth, and the first a <b> in an <a> (a match):
    // a memo the two shared would give the first its answer for the <c>
    expect(first.feed("<r><c><b/>")).toBeUndefined()
    expect(second.feed("<r><a><x/>")).toBeUndefined()
    expect(first.feed("</c><a><b/></a></r>")).toBeUndefined()
    expect(second.feed("</a></r>")).toBeUndefined()
    expect(first.end() ?? second.end()).toBeUndefined()
    expect(log).toEqual(["first //a/b"])
  })

  it("building the same rules again reuses their tables", () => {
    const before = compiledCount()
    logging("x", ["//reused-a", "//reused-a/b"], [])
    const after = compiledCount()
    logging("x", ["//reused-a", "//reused-a/b"], [])
    logging("y", ["//reused-a", "//reused-a/b"], [])
    // one new list kept (unless the cache was full), and the same list again adds none
    expect(after - before).toBeLessThanOrEqual(1)
    expect(compiledCount()).toBe(after)
    if (before < MAX_COMPILED) expect(after).toBe(before + 1)
  })

  it(`many distinct rule sets keep at most ${MAX_COMPILED} tables, and those past the cap still match their own paths`, () => {
    try {
      clearCompiled()
      // progress: k up to 4 x the cap
      for (let k = 0; k < 4 * MAX_COMPILED; k++) {
        const log: Array<string> = []
        const tokenizer = logging(`set${k}`, [`//e${k}`, `//e${k}/f`], log)
        expect(tokenizer.feed(`<r><e${k}><f/></e${k}><e${k + 1}><f/></e${k + 1}></r>`) ?? tokenizer.end()).toBeUndefined()
        expect(log).toEqual([`set${k} //e${k}`, `set${k} //e${k}/f`])
        expect(compiledCount()).toBeLessThanOrEqual(MAX_COMPILED)
      }
      expect(compiledCount()).toBe(MAX_COMPILED)
    } finally {
      // the other tests and readers in this worker start from an empty cache again
      clearCompiled()
    }
  })
})
