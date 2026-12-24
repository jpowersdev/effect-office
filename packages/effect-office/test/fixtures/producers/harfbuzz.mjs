// Packs HarfBuzz's shaping tests, as collected by bloodbuzz (https://github.com/jpowersdev/bloodbuzz),
// into fixtures/harfbuzz. Usage: node harfbuzz.mjs <bloodbuzz checkout> <hr-shape binary>
//
// The tests were written over many years and each shows only some of the result, such as the names of
// the glyphs without their places. The reference shaper has to pass each test as written, and is then
// asked for all of the result, which is what goes in the fixture.
import { execFile } from "node:child_process"
import { mkdirSync, readFileSync, writeFileSync } from "node:fs"
import { availableParallelism } from "node:os"
import { promisify } from "node:util"
import { brotliCompressSync, constants } from "node:zlib"

const [, , root, shaper] = process.argv
const run = promisify(execFile)

// Parts of fonts that are not free to share, though HarfBuzz has them in its repository
const unfree = /Iskoola Pota|AdobeDevanagari|Zawgyi|MehrType/

const shows = new Set(["ned", "no-clusters", "no-glyph-names", "no-positions", "show-flags", "verify", "font-funcs"])
const valued = new Set(["direction", "features", "language", "script", "variations"])
const scripts = {
  Aran: "Arab",
  Cyrs: "Cyrl",
  Geok: "Geor",
  Hans: "Hani",
  Hant: "Hani",
  Jamo: "Hang",
  Latf: "Latn",
  Latg: "Latn",
  Syre: "Syrc",
  Syrj: "Syrc",
  Syrn: "Syrc"
}

const feature = (text) => {
  const [, sign, , tag, start, colon, end, , value] =
    /^([+-]?)\s*(['"]?)(\w{1,4})\2\s*(?:\[(-?\d+)?(?:([:;])(-?\d+)?)?\])?\s*(=?)\s*(\S*)$/.exec(text)
  const from = start === undefined ? 0 : Number(start)
  return {
    tag: tag.padEnd(4),
    value: value === "" ? sign === "-" ? 0 : 1 : value === "on" ? 1 : value === "off" ? 0 : Number(value),
    ...(from === 0 ? {} : { start: from }),
    ...(end !== undefined && Number(end) >= 0
      ? { end: Number(end) }
      : start !== undefined && colon === undefined
      ? { end: from + 1 }
      : {})
  }
}

const parse = (options) => {
  const words = options.split(/\s+/).filter(Boolean)
  const found = new Map()
  for (let i = 0; i < words.length; i++) {
    const [name, ...rest] = words[i].slice(2).split("=")
    const value = rest.length === 0 && valued.has(name) ? words[++i] : rest.join("=")
    const plain = value.replace(/^(["'])(.*)\1$/, "$2")
    found.set(name, found.has(name) && name === "features" ? `${found.get(name)},${plain}` : plain)
  }
  return found
}

const codes = (text) => text === undefined ? undefined : text.split(",").map((code) => Number.parseInt(code.slice(2), 16))

const nameOf = (bytes) => Buffer.from(bytes).toString("latin1").replaceAll("\0", "")

const fonts = new Map()
const fontAt = (path) => {
  if (!fonts.has(path)) fonts.set(path, readFileSync(`${root}/vendor/harfrust/harfrust/${path}`))
  return fonts.get(path)
}

const pack = async (test) => {
  const options = parse(test.options)
  if (unfree.test(nameOf(fontAt(test.font)))) return { left: test.id }
  const ask = async (args) => {
    // One paragraph, even with newlines in it
    const { stdout } = await run(shaper, [
      `--font-file=${root}/vendor/harfrust/harfrust/${test.font}`,
      "-u",
      test.codepoints.map((code) => `U+${code.toString(16).padStart(4, "0")}`).join(","),
      "--single-par",
      ...args
    ], { env: { LANG: "C" } })
    return stdout.trim()
  }
  const written = [...options].map(([name, value]) => value === "" ? `--${name}` : `--${name}=${value}`)
  const seen = await ask(written)
  if (seen !== test.expected.trim()) console.error(`${test.id} ${test.options}: the reference gives ${seen}, not ${test.expected}`)
  const asked = written.filter((option) => !shows.has(option.slice(2).split("=")[0]))
  const expected = await ask([...asked, "--no-glyph-names", "--show-flags"])
  const script = options.get("script")
  const scriptName = script === undefined ? undefined : script[0].toUpperCase() + script.slice(1).toLowerCase()
  return {
    group: `${test.suite} ${test.group}`,
    packed: {
      id: test.id,
      font: test.font.replace("tests/fonts/", ""),
      face: options.has("face-index") ? Number(options.get("face-index")) : undefined,
      text: test.codepoints,
      before: codes(options.get("unicodes-before")),
      after: codes(options.get("unicodes-after")),
      size: options.get("font-size")?.split(",").map(Number),
      pointSize: options.has("font-ptem") ? Number(options.get("font-ptem")) : undefined,
      axes: options.get("variations")?.split(",").map((axis) => {
        const [tag, value] = axis.split("=")
        return { tag: tag.padEnd(4), value: Number(value) }
      }),
      features: options.get("features")?.split(",").map(feature),
      direction: { l: "ltr", r: "rtl", t: "ttb", b: "btt" }[options.get("direction")?.[0]],
      script: scripts[scriptName] ?? scriptName,
      language: options.get("language"),
      level: options.has("cluster-level") ? Number(options.get("cluster-level")) : undefined,
      selector: options.has("not-found-variation-selector-glyph")
        ? Number(options.get("not-found-variation-selector-glyph"))
        : undefined,
      flags: Object.entries({
        beginningOfText: "bot",
        endOfText: "eot",
        removeIgnorables: "remove-default-ignorables",
        preserveIgnorables: "preserve-default-ignorables",
        unsafeToConcat: "unsafe-to-concat",
        safeToInsertTatweel: "safe-to-insert-tatweel"
      }).flatMap(([flag, option]) => options.has(option) ? [flag] : []),
      expected
    }
  }
}

const tests = readFileSync(`${root}/.cache/corpus.jsonl`, "utf8").trim().split("\n").map((line) => JSON.parse(line))
const results = []
const workers = Array.from({ length: availableParallelism() }, async (_, worker, count = availableParallelism()) => {
  for (let i = worker; i < tests.length; i += count) results[i] = await pack(tests[i])
})
await Promise.all(workers)

const left = results.flatMap((result) => result.left ?? [])
const groups = {}
for (const { group, packed } of results) if (group !== undefined) (groups[group] ??= []).push(packed)
const used = [...new Set(Object.values(groups).flat().map((test) => test.font))].sort((a, b) => a < b ? -1 : 1)
const files = used.map((font) => readFileSync(`${root}/vendor/harfrust/harfrust/tests/fonts/${font}`))
const compress = (bytes) =>
  brotliCompressSync(bytes, {
    params: { [constants.BROTLI_PARAM_LGWIN]: 24, [constants.BROTLI_PARAM_SIZE_HINT]: bytes.length }
  })
const out = new URL("../harfbuzz/", import.meta.url)
mkdirSync(out, { recursive: true })
const index = { fonts: used.map((font, i) => [font, files[i].length]), groups }
writeFileSync(new URL("tests.json.br", out), compress(Buffer.from(JSON.stringify(index))))
writeFileSync(new URL("fonts.br", out), compress(Buffer.concat(files)))
console.log({ tests: tests.length - left.length, fonts: used.length, left })
