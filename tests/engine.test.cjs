const fs = require("node:fs"),
  os = require("node:os"),
  path = require("node:path")
const { test } = require("node:test"),
  assert = require("node:assert/strict")
const { Session } = require("../dist/test/engine.cjs")
const { unzipSync, zipSync } = require("fflate")
function fixture(t, ext = "csv", data = "") {
  const folder = fs.mkdtempSync(path.join(os.tmpdir(), "folio-test-")),
    file = path.join(folder, "file." + ext)
  fs.writeFileSync(file, data)
  t.after(() => fs.rmSync(folder, { recursive: true, force: true }))
  return file
}
function open(t, file, backup) {
  const s = new Session(file, backup)
  t.after(() => s.close())
  return s
}
function example(t, ext, name = "blank") {
  return fixture(t, ext, fs.readFileSync("templates/" + name + "." + ext))
}
test("CSV preserves BOM, unaffected quotes, line breaks and trailing fields on repeated saves", (t) => {
  const file = fixture(t, "csv", '\uFEFFname;info;x\r\n"Oak";"a ""quote""\r\nline";\r\nFir;tree;3')
  const s = open(t, file)
  assert.deepEqual(s.row(0, 1), ["Oak", 'a "quote"\r\nline', ""])
  assert.equal(s.model().sheets[0].rows, 3)
  s.edit([["0:1:2", '你好;"a"']])
  s.save()
  s.edit([
    ["0:2:0", "Maple"],
    ["0:3:1", "four"],
  ])
  s.save()
  assert.equal(
    fs.readFileSync(file, "utf8"),
    '\uFEFFname;info;x\r\n"Oak";"a ""quote""\r\nline";"你好;""a"""\r\nMaple;tree;3\r\n;four\r\n'
  )
  assert.equal(open(t, file).row(0, 1)[2], '你好;"a"')
})
test("CSV handles CR, LF and CRLF, blank rows and UTF-8 split at chunk boundaries", (t) => {
  for (const eol of ["\r", "\n", "\r\n"]) {
    const text = "a,b" + eol + eol + Array.from({ length: 333 }, (_, i) => i + ',"x,y"').join(eol) + eol
    const s = open(t, fixture(t, "csv", text))
    assert.equal(s.model().sheets[0].rows, 335)
    for (const r of [2, 127, 128, 129, 255, 256, 334])
      assert.deepEqual(s.row(0, r), [String(r - 2), "x,y"])
  }
  const file = fixture(t, "csv", 'h,h\n"' + "x".repeat(2 * 1024 * 1024 - 6) + '😺\n!",bar\nend,ok')
  const s = open(t, file)
  assert.equal(s.row(0, 1)[0].slice(-4), "😺\n!")
  assert.equal(s.row(0, 2)[0], "end")
})
test("TSV, empty file, sparse append, undo/redo and backup", (t) => {
  const file = fixture(t, "tsv")
  const s = open(t, file)
  const undo = s.edit([["0:2:2", "v\tw"]])
  const redo = s.edit(undo)
  assert.equal(s.model().sheets[0].rows, 0)
  s.edit(redo)
  const backup = s.backup()
  assert.equal(fs.statSync(file).size, 0)
  assert.equal(open(t, file, backup).row(0, 2)[2], "v\tw")
  s.save()
  assert.equal(fs.readFileSync(file, "utf8"), '\n\n\t\t"v\tw"\n')
})
test("find wraps and sort/filter leave physical rows in place", async (t) => {
  const file = fixture(t, "csv", "id,item\n10,pear\n2,peach\n0,apple")
  const s = open(t, file)
  assert.deepEqual(s.view(0, 0, "", 1), [0, 3, 2, 1])
  assert.deepEqual(s.view(0, 1, "pe", 0), [0, 1, 2])
  assert.deepEqual(await s.find("apple", { r: 3, c: 1, s: 0 }), { r: 3, c: 1 })
  assert.equal(s.row(0, 1)[0], "10")
})
test("file conflicts, malformed quotes, protection and invalid edits fail safely", (t) => {
  const file = fixture(t, "csv", "a,b")
  const s = open(t, file)
  s.edit([["0:0:1", "value"]])
  fs.writeFileSync(file, "changed outside")
  assert.throws(() => s.save(), /changed on disk/)
  assert.equal(fs.readFileSync(file, "utf8"), "changed outside")
  assert.throws(() => s.edit([["0:1:16384", "a"]]), /outside/)
  assert.throws(() => open(t, fixture(t, "csv", '"unclosed')), /Unclosed/)
  assert.throws(() => open(t, fixture(t, "csv", Buffer.from([255, 254, 0]))), /UTF-8/)
  const parts = unzipSync(fs.readFileSync(example(t, "xlsx")))
  parts["xl/workbook.xml"] = Buffer.from(
    Buffer.from(parts["xl/workbook.xml"])
      .toString()
      .replace("<workbookProtection", '<workbookProtection lockStructure="1"')
  )
  assert.throws(() => open(t, fixture(t, "xlsx", zipSync(parts))), /Protected/)
})
test("Excel updates cells, preserves other parts and calculates a bounded formula subset", (t) => {
  const file = example(t, "xlsx", "practice"),
    s = open(t, file)
  const before = unzipSync(fs.readFileSync(file))
  assert.equal(s.range(0, [1], 5, 1)[0][0].display, "168")
  s.edit([
    ["0:1:3", "10"],
    ["0:25:5", "=SUM(F2:F3)"],
    ["0:3:0", " A & B "],
    ["1:7:27", "0012"],
    ["1:8:0", "=A9"],
  ])
  s.save()
  const r = open(t, file)
  assert.equal(r.range(0, [1], 5, 1)[0][0].display, "280")
  assert.equal(r.range(0, [25], 5, 1)[0][0].display, "1060")
  assert.equal(r.range(1, [8], 0, 1)[0][0].display, "=A9")
  assert.equal(r.row(0, 3)[0], " A & B ")
  assert.equal(r.row(1, 7)[27], "0012")
  assert.deepEqual(unzipSync(fs.readFileSync(file))["xl/styles.xml"], before["xl/styles.xml"])
  const saved = fs.readFileSync(file)
  s.edit([["0:1:2", '=UNSUPPORTED("test")']])
  assert.throws(() => s.save(), /Unsupported formula/)
  assert.ok(fs.readFileSync(file).equals(saved))
})
test("Word paragraphs, run formatting, XML escaping and inserted lines round-trip", (t) => {
  const file = example(t, "docx"),
    s = open(t, file)
  s.edit([
    [
      "p:0",
      {
        id: 0,
        style: "Heading1",
        align: "center",
        runs: [{ text: '<Office> & "you"', bold: true, color: "#FF8000" }],
      },
    ],
    [
      "p:-1",
      { id: -1, style: "Normal", align: "left", runs: [{ text: "café\ntea\t🫖", italic: true }] },
    ],
    ["order", [0, -1]],
  ])
  s.save()
  const [first, second] = open(t, file).model().paragraphs
  assert.equal(first.style, "Heading1")
  assert.equal(first.align, "center")
  assert.equal(first.runs[0].text, '<Office> & "you"')
  assert.equal(first.runs[0].bold, true)
  assert.equal(second.runs[0].text, "café\ntea\t🫖")
})
test("slides edit, reorder, duplicate and add objects", (t) => {
  const file = example(t, "pptx"),
    s = open(t, file)
  const slides = structuredClone(s.model().slides)
  const shape = slides[0].shapes[4]
  shape.text = "Folio & Co.\nNotes"
  shape.x = 23
  shape.size = 37
  slides.push(structuredClone(slides[0]))
  slides.push({ ref: -1, background: "#010203", shapes: [{ ...shape, id: -1, text: "Final" }] })
  slides.unshift(slides.splice(1, 1)[0])
  s.edit([["deck", slides]])
  s.save()
  const out = open(t, file).model().slides
  assert.equal(out.length, 5)
  assert.equal(out[1].shapes[4].text, shape.text)
  assert.equal(out[3].shapes[4].x, 23)
  assert.equal(out[4].background, "#010203")
  assert.equal(out[4].shapes[0].text, "Final")
})

test("sparse recovery survives a save, undo and a later edit", (t) => {
  const file = fixture(t, "csv", "a,b\n" + "x,1\n".repeat(30000)),
    s = open(t, file)
  const undo = s.edit([["0:1:1", "2"]])
  s.save()
  s.edit(undo)
  s.edit([["0:30000:1", "3"]])
  const journal = s.backup()
  assert.ok(journal.length < 500)
  const recovered = open(t, file, journal)
  assert.equal(recovered.row(0, 1)[1], "1")
  assert.equal(recovered.row(0, 30000)[1], "3")
  fs.writeFileSync(file, "different")
  assert.throws(() => open(t, file, journal), /changed/)
})
test("column analysis streams beyond the interactive sorting limit", async (t) => {
  const file = fixture(t, "csv", "n,label\n" + "2,a\n4,b\n,c\n".repeat(40000))
  const s = open(t, file)
  assert.throws(() => s.view(0, 0, "", 1), /100,000/)
  assert.deepEqual(await s.profile(0, 0), {
    rows: 120000,
    missing: 40000,
    numeric: 80000,
    duplicates: 79998,
    sum: 240000,
    average: 3,
    min: 2,
    max: 4,
  })
})
