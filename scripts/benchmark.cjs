const fs = require("node:fs"),
  os = require("node:os"),
  path = require("node:path")
const { Session } = require("../dist/test/engine.cjs")
const assert = require("node:assert/strict")
const n = Number(process.argv[2] ?? 1000000),
  padding = Number(process.argv[3] ?? 0)
const folder = fs.mkdtempSync(path.join(os.tmpdir(), "folio-bench-")),
  file = path.join(folder, "bench.csv")
const time = (t) => Math.round((performance.now() - t) * 100) / 100
try {
  const row = 'oak,12.50,"north, east",42,' + "x".repeat(padding) + "\r\n"
  const buf = Buffer.from(row.repeat(8192))
  const expected = Buffer.byteLength(row) * n
  const disk = fs.statfsSync(folder)
  if (disk.bavail * disk.bsize < expected * 2 + 1024 ** 3)
    throw Error("Insufficient free space for source and saved copy.")
  const fd = fs.openSync(file, "wx")
  for (let i = 0; i < n; i += 8192)
    fs.writeFileSync(fd, buf.subarray(0, Math.min(n - i, 8192) * row.length))
  fs.closeSync(fd)
  assert.equal(fs.statSync(file).size, expected)
  console.log({ rows: n, bytes: expected })
  const start = performance.now(),
    session = new Session(file)
  const indexMs = time(start)
  assert.equal(session.model().sheets[0].rows, n)
  const t = performance.now()
  assert.equal(session.row(0, n - 1)[2], "north, east")
  const lastRowMs = time(t)
  session.edit([["0:" + (n - 1) + ":1", "99.99"]])
  const t2 = performance.now()
  session.save()
  const saveMs = time(t2)
  session.close()
  const check = fs.openSync(file, "r"),
    tail = Buffer.alloc(row.length)
  fs.readSync(check, tail, 0, tail.length, expected - tail.length)
  fs.closeSync(check)
  assert.equal(tail.toString(), row.replace("12.50", "99.99"))
  assert.equal(fs.statSync(file).size, expected)
  console.log({
    indexMs,
    lastRowMs,
    saveMs,
    peakRssMiB: Math.ceil(process.resourceUsage().maxRSS / 1024),
  })
} finally {
  fs.rmSync(folder, { recursive: true, force: true })
}
