// Writes <name>.expected.txt for each produced .docx, as mammoth reads it. See README.md.
// mammoth's raw text drops line breaks inside a paragraph, so this reads its HTML instead
// and turns <br /> into a line break.
const fs = require("node:fs")
const path = require("node:path")
const mammoth = require("mammoth")

const dir = process.argv[2]

const entities = { "&amp;": "&", "&lt;": "<", "&gt;": ">", "&quot;": "\"", "&#39;": "'" }

const toText = (html) =>
  html
    .replace(/<br \/>/g, "\n")
    .replace(/<\/(p|h[1-6]|li|td|th)>/g, "\n\n")
    .replace(/<[^>]+>/g, "")
    .replace(/&(amp|lt|gt|quot|#39);/g, (e) => entities[e])

const main = async () => {
  for (const name of fs.readdirSync(dir).filter((f) => f.endsWith(".docx")).sort()) {
    const { value } = await mammoth.convertToHtml({ path: path.join(dir, name) }, { ignoreEmptyParagraphs: false })
    // Footnotes are listed after the body; the body's text is what is compared.
    const body = value.replace(/<ol><li id="footnote-[\s\S]*$/, "").replace(/<sup><a href="#footnote-[^<]*<\/a><\/sup>/g, "")
    fs.writeFileSync(path.join(dir, name.replace(/\.docx$/, ".expected.txt")), toText(body))
  }
}

main().catch((error) => {
  console.error(error)
  process.exit(1)
})
