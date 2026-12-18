import { address, key, letter, type Grid, type Patch } from "../src/model"
import { raw, display, functions, parseFormula, type Datum } from "../src/formula"
import {
  bar,
  stage,
  foot,
  div,
  el,
  button,
  input,
  divider,
  spacer,
  request,
  edit,
  panel,
  closeRail,
  showError,
  toast,
  command,
  copy,
  bindKey,
  resize,
  lifetime,
  select,
} from "./ui"

type Point = { r: number; c: number }
const same = (a: Point, b: Point) => a.r === b.r && a.c === b.c
const ref = (p: Point) => letter(p.c) + (p.r + 1)
const fmt = (n: number) => n.toLocaleString("en-US", { maximumFractionDigits: 4 })
const H = 31,
  L = 58,
  W = 128,
  MAX = 12_000_000
let workbookColors = true
let lastSheet = 0,
  lastPoint: Point = { r: 0, c: 0 }
export function sheets(model: Grid) {
  const csv = !!model.delimiter
  let sheet = Math.min(model.sheets.length - 1, lastSheet),
    info = model.sheets[sheet]
  let cur = { ...lastPoint },
    anchor = cur,
    order: number[] | undefined,
    freeze = true
  let widthMap = new Map<number, number>(),
    lefts: number[] = [],
    rowCount = 0,
    colCount = 0
  let first = 0,
    scale = 1,
    requestId = 0,
    statsId = 0,
    editor: HTMLTextAreaElement | undefined
  let drag: Point | undefined,
    contents = new Map<number, Datum[]>(),
    baseCol = 0
  const cellId = input("Go to cell", "A1"),
    fx = el("textarea", "formula")
  fx.placeholder = csv ? "Cell value" : "Value or formula"
  fx.rows = 1
  fx.setAttribute("aria-label", "Cell value")
  const hint = div("popup suggestions")
  hint.hidden = true
  const result = el("output", "formula-result")
  const formula = div("formula-row", cellId, el("i", "fx", "ƒx"), fx, result, hint)
  result.hidden = true
  function preview(value: Datum) {
    result.hidden = !value || typeof value !== "object" || !value.raw.startsWith("=")
    if (result.hidden || typeof value !== "object" || !value) return
    result.textContent = (value.note && !value.error ? "Saved  " : "= ") + value.display
    result.classList.toggle("problem", !!value.error)
    result.title = value.note ?? value.display
  }
  const surface = div("surface"),
    extent = div("extent", surface),
    scroll = div("grid-scroll", extent)
  function applyFormat(node: HTMLElement, datum: Datum) {
    if (csv || !workbookColors) return
    const style = datum && typeof datum === "object" ? datum.style : undefined
    Object.assign(node.style, model.workbookStyle, style)
  }
  scroll.classList.toggle("native-colors", !csv && workbookColors)
  scroll.tabIndex = 0
  scroll.setAttribute("role", "grid")
  stage.append(formula, scroll)
  const tabs = div("tabs"),
    stats = div("stats"),
    summary = div("summary")
  foot.append(tabs, spacer(), stats, summary)
  const actual = (r: number) => order?.[r] ?? r
  const width = (c: number) => widthMap.get(c) ?? W
  const at = ({ r, c }: Point) => contents.get(r)?.[c - baseCol]
  const range = (rows: number[], col: number, width: number, formatted = false) =>
    request<Datum[][]>("range", { sheet, rows, col, width, formatted })
  const bounds = () => ({
    top: Math.min(anchor.r, cur.r),
    bottom: Math.max(anchor.r, cur.r),
    left: Math.min(anchor.c, cur.c),
    right: Math.max(anchor.c, cur.c),
  })
  function measured() {
    const { top, bottom, left, right } = bounds()
    return [bottom - top + 1, right - left + 1]
  }
  async function selection() {
    const { top, left } = bounds(),
      [h, w] = measured()
    if (h > 5000 || h * w > 100000) throw Error("Choose at most 5,000 rows and 100,000 cells.")
    const data = await range(
      Array.from({ length: h }, (_, i) => actual(top + i)),
      left,
      w
    )
    return data.map((row) => Array.from({ length: w }, (_, i) => display(row[i])))
  }
  async function statsUpdate() {
    const seq = ++statsId,
      [h, w] = measured()
    stats.textContent = h * w > 1 ? fmt(h * w) + " cells" : ""
    if (h * w === 1 || h > 5000 || h * w > 100000) return
    const data = await selection()
    if (seq !== statsId) return
    const nums = data
      .flat()
      .filter((v) => v.trim() && Number.isFinite(+v))
      .map(Number)
    if (!nums.length) return
    const sum = nums.reduce((a, b) => a + b, 0)
    stats.replaceChildren(
      el("span", "", "Average  " + fmt(sum / nums.length)),
      el("span", "", "Sum  " + fmt(sum)),
      el("span", "", "Count  " + nums.length)
    )
  }
  function layout() {
    rowCount =
      order?.length ?? Math.min(csv ? Number.MAX_SAFE_INTEGER : 1048576, Math.max(info.rows + 50, 120))
    colCount = Math.min(16384, Math.max(info.cols + 6, 18))
    lefts = [L]
    for (let c = 0; c < colCount; c++) lefts.push(lefts[c] + width(c))
    extent.style.width = lefts[colCount] + "px"
    const h = scroll.clientHeight,
      total = H * (rowCount + 1)
    extent.style.height = Math.min(MAX, total) + "px"
    surface.style.width = scroll.clientWidth + "px"
    surface.style.height = h + "px"
    scale = total > MAX ? (total - h) / (MAX - h) : 1
    summary.textContent =
      (order ? fmt(order.length) + " of " : "") + fmt(info.rows) + " rows × " + fmt(info.cols) + " cols"
    scroll.setAttribute("aria-rowcount", String(rowCount))
    scroll.setAttribute("aria-colcount", String(colCount))
  }
  function styleCell(node: HTMLElement, r: number, c: number) {
    const b = bounds()
    node.classList.toggle("selected", r >= b.top && r <= b.bottom && c >= b.left && c <= b.right)
    node.classList.toggle("current", r === cur.r && c === cur.c)
  }
  function highlight() {
    for (const n of surface.querySelectorAll<HTMLElement>(".cell"))
      styleCell(n, +n.dataset.r!, +n.dataset.c!)
    cellId.value = ref({ r: actual(cur.r), c: cur.c })
    if (document.activeElement !== fx) fx.value = raw(at(cur))
    preview(at(cur))
  }
  function position(r: number, c: number) {
    return {
      left: lefts[c] - scroll.scrollLeft,
      top: (r === 0 && freeze ? 1 : r - first + 1) * H,
      width: width(c),
    }
  }
  function box(node: HTMLElement, left: number, top: number, width: number) {
    Object.assign(node.style, { left: left + "px", top: top + "px", width: width + "px" })
    return node
  }
  function paint(rows: number[], start: number, end: number) {
    const fragment = document.createDocumentFragment()
    fragment.append(box(div("corner"), 0, 0, L))
    for (let c = start; c < end; c++) {
      const handle = el("i", "width-handle")
      handle.onpointerdown = (e) => {
        e.preventDefault()
        const x = e.clientX,
          initial = width(c)
        document.onpointermove = (ev) => {
          widthMap.set(c, Math.max(55, Math.min(720, initial + ev.clientX - x)))
          layout()
          paint(rows, start, end)
        }
        document.onpointerup = () => {
          document.onpointermove = document.onpointerup = null
          void render()
        }
      }
      const header = div("col-head" + (c === cur.c ? " active" : ""), letter(c), handle)
      header.onclick = (e) => {
        if (e.target !== handle) {
          anchor = { r: 0, c }
          cur = { r: Math.max(0, (order?.length ?? info.rows) - 1), c }
          highlight()
          statsUpdate().catch(showError)
        }
      }
      fragment.append(box(header, lefts[c] - scroll.scrollLeft, 0, width(c)))
    }
    for (const r of rows) {
      const y = position(r, start).top
      const number = div("row-head" + (r === cur.r ? " active" : ""), String(actual(r) + 1))
      number.onclick = () => {
        anchor = { r, c: 0 }
        cur = { r, c: Math.max(0, info.cols - 1) }
        highlight()
        statsUpdate().catch(showError)
      }
      fragment.append(box(number, 0, y, L))
      for (let c = start; c < end; c++) {
        const datum = at({ r, c }),
          v = display(datum)
        const node = div("cell" + (r === 0 && freeze ? " frozen" : ""))
        applyFormat(node, datum)
        node.textContent = v
        node.dataset.r = String(r)
        node.dataset.c = String(c)
        node.setAttribute("role", "gridcell")
        if (v && Number.isFinite(+v)) node.classList.add("number")
        if (raw(datum).startsWith("=") && v !== raw(datum)) node.classList.add("computed")
        if (v.length > 18) node.title = v.slice(0, 512)
        if (datum && typeof datum === "object") {
          node.title = datum.note ?? datum.raw
          if (datum.error) node.classList.add("problem")
        }
        styleCell(node, r, c)
        fragment.append(box(node, lefts[c] - scroll.scrollLeft, y, width(c)))
      }
    }
    surface.replaceChildren(fragment)
    if (contents.has(cur.r) && cur.c >= start && cur.c < end) {
      if (document.activeElement !== fx) fx.value = raw(at(cur))
      preview(at(cur))
    }
  }
  async function render() {
    const id = ++requestId
    first = Math.floor((scroll.scrollTop * scale) / H)
    const start = Math.max(0, lefts.findIndex((x) => x > scroll.scrollLeft + L) - 1)
    let end = start
    while (end < colCount && lefts[end] < scroll.scrollLeft + scroll.clientWidth) end++
    if (end === start) return
    const rows: number[] = []
    if (freeze) rows.push(0)
    for (
      let r = first + (freeze ? 1 : 0);
      r < Math.min(rowCount, first + Math.ceil(scroll.clientHeight / H));
      r++
    )
      rows.push(r)
    const data = await range(rows.map(actual), start, end - start, !csv && workbookColors)
    if (id !== requestId || !surface.isConnected) return
    baseCol = start
    contents = new Map(rows.map((r, i) => [r, data[i]]))
    paint(rows, start, end)
  }
  function reload() {
    layout()
    render().catch(showError)
  }
  function finish() {
    if (editor) {
      const old = editor
      editor = undefined
      old.remove()
    }
    hint.hidden = true
  }
  function go(p: Point, extend = false) {
    finish()
    cur = { r: Math.max(0, Math.min(p.r, rowCount - 1)), c: Math.max(0, Math.min(p.c, colCount - 1)) }
    if (!extend) anchor = cur
    lastPoint = cur
    if (!(cur.r === 0 && freeze) && cur.r < first + (freeze ? 1 : 0))
      scroll.scrollTop = Math.max(0, Math.ceil(((cur.r - (freeze ? 1 : 0)) * H) / scale))
    else if ((cur.r - first + 2) * H > scroll.clientHeight)
      scroll.scrollTop = Math.ceil(((cur.r + 2 - Math.floor(scroll.clientHeight / H)) * H) / scale)
    if (lefts[cur.c] < scroll.scrollLeft + L) scroll.scrollLeft = lefts[cur.c] - L
    else if (lefts[cur.c + 1] > scroll.scrollLeft + scroll.clientWidth)
      scroll.scrollLeft = lefts[cur.c + 1] - scroll.clientWidth
    highlight()
    statsUpdate().catch(showError)
    scroll.focus({ preventScroll: true })
    render().catch(showError)
  }
  function update(value: string, refresh = true) {
    const r = actual(cur.r),
      c = cur.c
    if (raw(at(cur)) === value) return
    edit([[key(sheet, r, c), value]], "Edit " + letter(c) + (r + 1))
    info.rows = Math.max(info.rows, r + 1)
    info.cols = Math.max(info.cols, c + 1)
    const row = contents.get(cur.r)
    if (row && c >= baseCol) row[c - baseCol] = value
    if (refresh) reload()
  }
  function begin(seed?: string) {
    if (!contents.has(cur.r) || cur.c < baseCol) return
    finish()
    const boxPos = position(cur.r, cur.c)
    const field = (editor = el("textarea", "inline"))
    applyFormat(field, at(cur))
    field.setAttribute("aria-label", "Edit " + cellId.value)
    field.value = seed ?? raw(at(cur))
    const adjust = () => {
      field.style.height = Math.min(130, Math.max(H, field.scrollHeight + 2)) + "px"
    }
    box(field, boxPos.left, boxPos.top, boxPos.width)
    // Keep input outside the paint layer so async reads cannot steal focus.
    scroll.append(field)
    field.style.top = boxPos.top + scroll.scrollTop + "px"
    field.style.left = boxPos.left + scroll.scrollLeft + "px"
    field.oninput = () => {
      fx.value = field.value
      update(field.value)
      adjust()
    }
    field.onblur = () => {
      if (editor === field) finish()
    }
    field.onkeydown = moveFromInput
    field.onpaste = (e) => {
      e.stopPropagation()
      if (/[\t\n]/.test(e.clipboardData?.getData("text") ?? "")) paste(e)
    }
    field.focus({ preventScroll: true })
    field.select()
    if (seed !== undefined) {
      field.setSelectionRange(seed.length, seed.length)
      fx.value = seed
      update(seed)
    }
    adjust()
  }
  function moveFromInput(e: KeyboardEvent) {
    if (e.isComposing || e.altKey) return
    if (["Enter", "Tab", "Escape"].includes(e.key)) {
      e.preventDefault()
      e.stopPropagation()
      const step = e.shiftKey ? -1 : 1
      go({ r: cur.r + (e.key === "Enter" ? step : 0), c: cur.c + (e.key === "Tab" ? step : 0) })
    }
  }
  function paste(e: ClipboardEvent) {
    const text = e.clipboardData?.getData("text/plain")
    if (!text) return
    e.preventDefault()
    e.stopPropagation()
    const lines = text.replace(/\r\n?/g, "\n").replace(/\n$/, "").split("\n")
    const patch: Patch = []
    let maxC = 0
    for (const [i, line] of lines.entries()) {
      if (order && cur.r + i >= rowCount) break
      for (const [j, v] of line.split("\t").entries()) {
        if (patch.length >= 50000) return toast("Paste up to 50,000 cells at a time.")
        maxC = Math.max(maxC, cur.c + j)
        let value = v
        if (!csv && v.startsWith("=")) {
          // Only accept expressions in the same local grammar as typed formulas.
          try {
            parseFormula(v)
          } catch {
            value = "'" + v
          }
        }
        patch.push([key(sheet, actual(cur.r + i), cur.c + j), value])
      }
    }
    if (maxC >= 16384 || (!csv && cur.r + lines.length > 1048576))
      return toast("Paste exceeds the sheet boundary.")
    finish()
    edit(patch, "Paste cells")
    info.cols = Math.max(info.cols, maxC + 1)
    if (!order) info.rows = Math.max(info.rows, cur.r + lines.length)
    reload()
    scroll.focus()
  }
  scroll.onpaste = paste
  let scheduled = false
  scroll.onscroll = () => {
    finish()
    if (scheduled) return
    scheduled = true
    requestAnimationFrame(() => {
      scheduled = false
      render().catch(showError)
    })
  }
  scroll.addEventListener(
    "wheel",
    (e) => {
      if (scale > 1 && Math.abs(e.deltaY) > Math.abs(e.deltaX) && !e.ctrlKey) {
        e.preventDefault()
        scroll.scrollTop += Math.sign(e.deltaY) * Math.max(1, Math.round(Math.abs(e.deltaY) / scale))
      }
    },
    { passive: false }
  )
  function target(e: PointerEvent) {
    const cell = (e.target as HTMLElement).closest<HTMLElement>(".cell")
    return cell ? { r: +cell.dataset.r!, c: +cell.dataset.c! } : undefined
  }
  surface.onpointerdown = (e) => {
    const p = target(e)
    if (!p || e.button !== 0) return
    e.preventDefault()
    finish()
    drag = p
    cur = p
    if (!e.shiftKey) anchor = p
    highlight()
    scroll.focus({ preventScroll: true })
  }
  surface.onpointerover = (e) => {
    const p = target(e)
    if (drag && p && !same(cur, p)) {
      cur = p
      highlight()
    }
  }
  window.addEventListener(
    "pointerup",
    (e) => {
      if (!drag) return
      lastPoint = cur
      if (same(drag, cur) && !e.shiftKey) begin()
      drag = undefined
      statsUpdate().catch(showError)
      render().catch(showError)
    },
    { signal: lifetime() }
  )
  cellId.onfocus = () => cellId.select()
  cellId.onkeydown = (e) => {
    if (e.key !== "Enter") return
    const p = address(cellId.value.trim())
    if (!p || p.c >= 16384 || p.r >= (csv ? info.rows + 50 : 1048576))
      return toast("Enter a valid address, for example B12.")
    order = undefined
    reset.hidden = true
    if (!csv) {
      rowCount = Math.max(rowCount, p.r + 1)
      info.rows = Math.max(info.rows, p.r + 1)
    }
    colCount = Math.max(colCount, p.c + 1)
    info.cols = Math.max(info.cols, p.c + 1)
    layout()
    go(p)
  }
  fx.onkeydown = moveFromInput
  fx.onblur = () => (hint.hidden = true)
  fx.oninput = () => {
    update(fx.value)
    const options = functions.filter((t) => ("=" + t).startsWith(fx.value.toUpperCase())).slice(0, 7)
    hint.hidden = csv || !fx.value.startsWith("=") || !options.length
    hint.replaceChildren(
      ...options.map((name) => {
        const b = button("Sigma", name, () => {}, name)
        b.onmousedown = (e) => {
          e.preventDefault()
          fx.value = "=" + name + "("
          update(fx.value)
          hint.hidden = true
          fx.focus()
        }
        return b
      })
    )
  }
  async function analyze() {
    const col = cur.c
    const body = div(
      "lesson",
      el("small", "eyebrow", "Column " + letter(col)),
      el("h2", "", "Scanning rows…"),
      button(
        "X",
        "Cancel scan",
        () => {
          void request("cancel", {})
          closeRail()
        },
        "Cancel"
      )
    )
    panel("Column summary", body)
    const info = await request<Record<string, number | null> | undefined>("profile", { sheet, col })
    if (!info) {
      if (body.isConnected) body.textContent = "Scan stopped."
      return
    }
    body.replaceChildren(
      el("small", "eyebrow", "Column " + letter(col)),
      el(
        "h2",
        "",
        info.numeric === 0
          ? "Text"
          : info.numeric === Number(info.rows) - Number(info.missing)
            ? "Numeric"
            : "Mixed data"
      )
    )
    for (const [field, n] of Object.entries(info)) {
      const line = div(
        "metric",
        el("span", "", field[0].toUpperCase() + field.slice(1)),
        el("strong", "", n === null ? "—" : fmt(n))
      )
      body.append(line)
    }
    body.append(
      el(
        "p",
        "",
        "Scans the entire source column after the header, including filtered rows. Duplicates count repeated nonblank values."
      )
    )
    if (info.duplicates === null)
      body.append(el("p", "", "Duplicate tracking reached its memory limit."))
  }
  async function chart() {
    const data = (await selection()).slice(0, 100)
    const values = data
      .map((row, i) => ({
        label: row.length > 1 ? row[0] : String(actual(bounds().top + i) + 1),
        v: row.at(-1)!,
      }))
      .filter((d) => d.v.trim() && Number.isFinite(+d.v))
    if (!values.length)
      return toast("Select a numeric range, optionally with labels in the first column.")
    const max = Math.max(1, ...values.map((d) => Math.abs(+d.v)))
    const graph = div("chart")
    for (const { label, v } of values) {
      const rect = div("chart-bar")
      rect.style.width = Math.max(1, (Math.abs(+v) * 100) / max) + "%"
      if (+v < 0) rect.classList.add("negative")
      graph.append(div("chart-line", el("span", "", label), div("track", rect), el("b", "", fmt(+v))))
    }
    const { top, bottom, right } = bounds()
    panel(
      "Chart",
      div(
        "lesson",
        el("small", "eyebrow", "Column " + letter(right)),
        el("h2", "", "Rows " + (top + 1) + "–" + (bottom + 1)),
        graph,
        el("p", "", "Preview of the first 100 selected rows. Negative values appear in orange.")
      )
    )
  }
  async function exportRange() {
    const data = await selection()
    const options = select(
      "Export format",
      { tsv: "Tab separated", json: "JSON", md: "Markdown", py: "Python list", sql: "SQL values" },
      "json",
      () => show()
    )
    const body = el("textarea", "export")
    body.readOnly = true
    function show() {
      const md = data.map(
        (row) => "| " + row.map((v) => v.replaceAll("|", "\\|").replaceAll("\n", " ")).join(" | ") + " |"
      )
      md.splice(1, 0, "|" + data[0].map(() => " --- |").join(""))
      body.value =
        options.value === "tsv"
          ? data.map((r) => r.join("\t")).join("\n")
          : options.value === "md"
            ? md.join("\n")
            : options.value === "sql"
              ? "VALUES\n" +
                data
                  .map((r) => "(" + r.map((v) => "'" + v.replaceAll("'", "''") + "'").join(", ") + ")")
                  .join(",\n")
              : JSON.stringify(data, null, 2)
    }
    show()
    panel(
      "Copy range",
      div(
        "form",
        options,
        body,
        button("Copy", "Copy to clipboard", () => copy(body.value), "Copy", "primary")
      )
    )
  }
  async function sort(dir: number, term = "") {
    const col = cur.c
    order = await request<number[]>("view", { sheet, col, term, dir })
    layout()
    go({ r: 0, c: col })
    closeRail()
    reset.hidden = false
  }
  const reset = button(
    "X",
    "Reset view",
    () => {
      order = undefined
      reset.hidden = true
      layout()
      go({ r: 0, c: cur.c })
    },
    "Reset"
  )
  reset.hidden = true
  function filter() {
    const term = input("Contains")
    panel(
      "Filter column " + letter(cur.c),
      div(
        "form",
        term,
        el("p", "", "The first row stays in place. Sorting and filtering only change this view."),
        button("Filter", "Apply filter", () => sort(0, term.value), "Apply filter", "primary")
      )
    )
    term.focus()
  }
  function find() {
    const term = input("Find text"),
      replace = input("Replace with")
    const next = button(
      "Search",
      "Find next",
      async () => {
        if (!term.value) return
        next.disabled = true
        try {
          const result = await request<Point | undefined>("find", {
            term: term.value,
            start: { ...cur, s: sheet, r: actual(cur.r) },
          })
          if (!result) return toast("No match found")
          order = undefined
          reset.hidden = true
          layout()
          go(result)
        } finally {
          next.disabled = false
        }
      },
      "Find next",
      "primary"
    )
    term.onkeydown = (e) => {
      if (e.key === "Enter") next.click()
    }
    panel(
      "Find & replace",
      div(
        "form",
        term,
        next,
        divider(),
        replace,
        button(
          "Replace",
          "Replace in cell",
          () => {
            const value = raw(at(cur)),
              i = value.toLowerCase().indexOf(term.value.toLowerCase())
            if (i >= 0 && term.value)
              update(value.slice(0, i) + replace.value + value.slice(i + term.value.length))
            else toast("Find a match first.")
          },
          "Replace in cell"
        )
      )
    )
    term.focus()
  }
  bindKey((e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "f") {
      e.preventDefault()
      find()
      return
    }
    if (e.target !== scroll) return
    const { r, c } = cur
    if (e.ctrlKey || e.metaKey) {
      if (e.key === "c") {
        e.preventDefault()
        selection()
          .then((rows) => copy(rows.map((row) => row.join("\t")).join("\n")))
          .catch(showError)
      }
      if (e.key === "Home" || e.key === "End") {
        e.preventDefault()
        go(e.key === "Home" ? { r: 0, c: 0 } : { r: info.rows - 1, c: info.cols - 1 })
      }
      return
    }
    const moves: Record<string, [number, number]> = {
      ArrowDown: [1, 0],
      ArrowUp: [-1, 0],
      ArrowLeft: [0, -1],
      ArrowRight: [0, 1],
      Tab: [0, e.shiftKey ? -1 : 1],
      PageDown: [15, 0],
      PageUp: [-15, 0],
    }
    if (moves[e.key]) {
      const [dr, dc] = moves[e.key]
      e.preventDefault()
      go({ r: r + dr, c: c + dc }, e.shiftKey && e.key !== "Tab")
    } else if (e.key === "Enter" || e.key === "F2") {
      e.preventDefault()
      begin()
    } else if (e.key === "Backspace" || e.key === "Delete") {
      const [h, w] = measured(),
        { top, left } = bounds()
      if (h * w > 50000) return toast("Clear up to 50,000 cells at a time.")
      edit(
        Array.from({ length: h * w }, (_, i) => [
          key(sheet, actual(top + Math.floor(i / w)), left + (i % w)),
          "",
        ]),
        "Clear cells"
      )
      reload()
    } else if (e.key.length === 1 && !e.altKey) {
      e.preventDefault()
      begin(e.key)
    }
  })
  const pin = button(
    "Pin",
    "Freeze first row",
    () => {
      freeze = !freeze
      pin.classList.toggle("active", freeze)
      reload()
    },
    "Freeze",
    "active"
  )
  bar.append(
    button("Search", "Find & replace", find, "Find"),
    divider(),
    button("ArrowDownAZ", "Sort ascending", () => sort(1)),
    button("ArrowUpAZ", "Sort descending", () => sort(-1)),
    button("Filter", "Filter", filter, "Filter"),
    reset,
    pin,
    divider(),
    button("ChartColumn", "Chart selection", chart, "Chart"),
    button("Sigma", "Analyze column", analyze, "Analyze"),
    button("Copy", "Copy range", exportRange, "Copy as"),
    spacer()
  )
  if (csv)
    bar.append(
      button("FileText", "Open as text", () => command("raw"), "Raw"),
      el("small", "badge", model.delimiter === "\t" ? "TSV" : "CSV")
    )
  else {
    const colors = button(
      "Palette",
      "Workbook colors",
      () => {
        workbookColors = !workbookColors
        scroll.classList.toggle("native-colors", workbookColors)
        colors.classList.toggle("active", workbookColors)
        colors.setAttribute("aria-pressed", String(workbookColors))
        reload()
      },
      "Colors",
      workbookColors ? "active" : ""
    )
    colors.setAttribute("aria-pressed", String(workbookColors))
    bar.append(colors, el("small", "badge", "XLSX"))
  }
  function switchSheet(id: number) {
    lastSheet = sheet = id
    info = model.sheets[id]
    order = undefined
    reset.hidden = true
    scroll.scrollTo(0, 0)
    widthMap.clear()
    tabs.replaceChildren(
      ...model.sheets.map((s, i) =>
        button(
          i === sheet ? "Sheet" : null,
          s.name,
          () => switchSheet(i),
          s.name,
          i === id ? "active" : ""
        )
      )
    )
    layout()
    go({ r: 0, c: 0 })
  }
  const initial = cur
  switchSheet(sheet)
  go(initial)
  resize(scroll, reload)
}
