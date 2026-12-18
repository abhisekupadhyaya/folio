// Drive the actual webview and file worker with a small stand-in for the VS Code message port.
import { chromium } from "playwright"
import { Worker } from "node:worker_threads"
import fs from "node:fs"
import os from "node:os"
import path from "node:path"
import assert from "node:assert/strict"
import colors from "./colors.cjs"
import { Session } from "../dist/test/engine.cjs"

const browser = await chromium.launch({ executablePath: process.env.CHROMIUM })
const folder = fs.mkdtempSync(path.join(os.tmpdir(), "folio-ui-"))
const errors = []
const screen = async (page, id) => {
  if (process.env.SCREENSHOTS) await page.screenshot({ path: "docs/" + id + ".png" })
}
async function run(name, filename, theme, exercise) {
  const file = path.join(folder, filename)
  if (name === "csv") fs.writeFileSync(file, "total,note\n" + "2,pear\n".repeat(7999998) + "3,end\n")
  else if (name.startsWith("colors.")) fs.writeFileSync(file, colors(name.split(".")[1]))
  else fs.copyFileSync("templates/" + name, file)
  const page = await browser.newPage({ viewport: { width: 1200, height: 756 } })
  page.setDefaultTimeout(8500)
  page.on("pageerror", (err) => {
    console.error(err)
    errors.push(err)
  })
  const worker = new Worker(path.resolve("dist/worker.js"))
  let seq = 0
  const jobs = new Map(),
    undo = [],
    redo = []
  const request = (action, args = {}) =>
    new Promise((resolve, reject) => {
      jobs.set(++seq, { resolve, reject })
      worker.postMessage({ id: seq, action, args })
    })
  worker.on("message", ({ id, error, result }) => {
    if (!id) return
    if (error) jobs.get(id).reject(Error(error))
    else jobs.get(id).resolve(result)
    jobs.delete(id)
  })
  await request("load", { path: file })
  const emit = (data) =>
    page.evaluate((data) => window.dispatchEvent(new MessageEvent("message", { data })), data)
  const refresh = async () =>
    emit({ event: "model", model: await request("model"), file: filename, theme })
  await page.exposeFunction("bridge", async (msg) => {
    try {
      switch (msg.action) {
        case "ready":
          await refresh()
          break
        case "edit":
          undo.push(await request("edit", msg))
          redo.length = 0
          break
        case "command": {
          if (msg.command === "save") {
            await request("save")
            await emit({ event: "saved" })
          }
          if (msg.command === "undo" && undo.length) {
            redo.push(await request("edit", { patch: undo.pop() }))
            await refresh()
          }
          if (msg.command === "redo" && redo.length) {
            undo.push(await request("edit", { patch: redo.pop() }))
            await refresh()
          }
          break
        }
        case "theme":
          theme = msg.theme
          break
        default:
          await emit({ reply: msg.id, result: await request(msg.action, msg) })
      }
    } catch (e) {
      if (!page.isClosed()) {
        errors.push(e)
        console.error(e)
      }
    }
  })
  await page.setContent('<div id="app"></div>')
  await page.addStyleTag({ path: "web/style.css" })
  await page.evaluate(() => (window.acquireVsCodeApi = () => ({ postMessage: window.bridge })))
  await page.addScriptTag({ path: "dist/app.js" })
  const button = (label) => page.getByRole("button", { name: label, exact: true })
  await page.locator(".mode").waitFor()
  const cell = (r, c) => page.locator('.cell[data-r="' + r + '"][data-c="' + c + '"]')
  const save = async () => {
    await button("Save").click()
    await page.waitForFunction(() => document.querySelector(".status").textContent === "Saved")
    const s = new Session(file)
    try {
      return { model: s.model(), row: s.row(0, 1), end: s.row(0, 7999999) }
    } finally {
      s.close()
    }
  }
  try {
    await exercise({ page, button, cell, save })
    await page.setViewportSize({ width: 490, height: 590 })
    assert.equal(await page.locator("body").evaluate((b) => b.scrollWidth <= b.clientWidth), true)
    console.log("Passed", filename)
  } catch (err) {
    await page.screenshot({ path: path.join(os.tmpdir(), "folio-failure.png") })
    throw err
  } finally {
    await worker.terminate()
    await page.close()
  }
}
try {
  const css = (locator, key) => locator.evaluate((node, key) => getComputedStyle(node)[key], key)
  await run("colors.xlsx", "Palette.xlsx", "light", async ({ page, cell, button }) => {
    for (const theme of ["light", "dark", "oled"]) {
      await button("Color theme").click()
      await button(theme).click()
      assert.equal(await css(cell(0, 0), "color"), "rgb(250, 251, 252)")
      assert.equal(await css(cell(0, 0), "backgroundColor"), "rgb(128, 0, 0)")
      assert.equal(await css(cell(0, 1), "backgroundColor"), "rgb(52, 86, 120)")
      assert.equal(await css(cell(0, 0), "borderBottomColor"), "rgb(17, 34, 51)")
      assert.equal(await css(cell(1, 1), "backgroundColor"), "rgb(64, 255, 64)")
    }
    await cell(0, 0).click()
    assert.equal(await css(page.locator(".inline"), "backgroundColor"), "rgb(128, 0, 0)")
    await button("Workbook colors").click()
    await page.waitForFunction(() => !document.querySelector(".cell")?.style.background)
    await button("Workbook colors").click()
    await page.waitForFunction(() => document.querySelector(".cell")?.style.background)
    assert.equal(await css(cell(0, 0), "color"), "rgb(250, 251, 252)")
  })
  await run("colors.pptx", "Palette.pptx", "dark", async ({ page, button, save }) => {
    const verify = async () => {
      for (const root of [page.locator(".canvas"), page.locator(".mini-frame").first()]) {
        assert.equal(await css(root, "backgroundColor"), "rgb(250, 251, 252)")
        const label = root.locator(".object.text")
        assert.equal(await css(label.locator(".shape-surface"), "backgroundColor"), "rgb(0, 128, 0)")
        assert.equal(await css(label.locator(".shape-surface"), "borderTopColor"), "rgb(17, 34, 51)")
        assert.equal(await css(label.locator(".slide-text span").first(), "color"), "rgb(250, 251, 252)")
        assert.equal(await css(label.locator(".slide-text span").last(), "color"), "rgb(128, 128, 128)")
        assert.equal(
          await css(label.locator(".slide-text span").last(), "backgroundColor"),
          "rgb(255, 255, 0)"
        )
        assert.equal(await root.locator(".decoration").count(), 2)
      }
    }
    await verify()
    await button("Color theme").click()
    await button("oled").click()
    await button("Present").click()
    await verify()
    await page.keyboard.press("Escape")
    await page.locator(".canvas .slide-text").click()
    await page.keyboard.press("End")
    await page.keyboard.insertText("!")
    const saved = (await save()).model.slides[0].shapes[0]
    assert.equal(saved.text, "One Two!")
    assert.deepEqual(
      saved.spans.map((s) => s.color),
      ["#FAFBFC", "#808080"]
    )
  })
  await run("practice.xlsx", "Studio orders.xlsx", "dark", async ({ page, button, cell, save }) => {
    await cell(1, 3).click()
    await page.locator(".inline").fill("12")
    await page.keyboard.press("Enter")
    await page.waitForFunction(
      () => document.querySelector('.cell[data-r="1"][data-c="5"]')?.textContent === "336"
    )
    await button("Undo").click()
    await page.waitForFunction(
      () => document.querySelector('.cell[data-r="1"][data-c="3"]')?.textContent === "6"
    )
    await button("Redo").click()
    await page.waitForFunction(
      () => document.querySelector('.cell[data-r="1"][data-c="3"]')?.textContent === "12"
    )
    await cell(1, 3).click()
    await cell(10, 3).click({ modifiers: ["Shift"] })
    await button("Chart selection").click()
    await page.locator(".chart").waitFor()
    assert.equal(await page.locator(".chart-line").count(), 10)
    await screen(page, "sheets")
    await button("Close panel").click()
    await button("Color theme").click()
    await button("oled").click()
    assert.equal(
      await page.locator("body").evaluate((el) => getComputedStyle(el).backgroundColor),
      "rgb(0, 0, 0)"
    )
    await button("Learn").click()
    await page.locator(".lesson").waitFor()
    await screen(page, "learn")
    await button("Close panel").click()
    await button("Analyze column").click()
    await page.locator(".metric").first().waitFor()
    assert.match(await page.locator(".metric").first().innerText(), /24/)
    await button("Close panel").click()
    assert.equal((await save()).row[3], "12")
  })
  await run("practice.xlsx", "Summary.xlsx", "light", async ({ page, button, cell, save }) => {
    const expression = "=COUNTIF('[1]Studio orders'!$B$2:$B$25,$A5)"
    await button("Exercises").click()
    await cell(4, 0).click()
    await page.locator(".inline").fill("North")
    await page.keyboard.press("Tab")
    await page.locator(".grid-scroll").evaluate((grid, formula) => {
      const clipboardData = new DataTransfer()
      clipboardData.setData("text/plain", formula)
      grid.dispatchEvent(new ClipboardEvent("paste", { clipboardData, cancelable: true, bubbles: true }))
    }, expression)
    const count = async (n) =>
      page.waitForFunction(
        (n) => document.querySelector('.cell[data-r="4"][data-c="1"]')?.textContent === String(n),
        n
      )
    await count(6)
    await cell(4, 1).click()
    assert.equal(await page.locator(".formula").inputValue(), expression)
    assert.equal(await page.locator(".formula-result").innerText(), "= 6")
    await page.locator(".formula").fill("=COUNTIF('Studio orders'!$B$2:$B$25,$A5)")
    await page.keyboard.press("Enter")
    await button("Studio orders").click()
    await cell(1, 1).click()
    await page.locator(".inline").fill("South")
    await page.keyboard.press("Enter")
    await button("Exercises").click()
    await count(5)
    await save()
  })
  await run("csv", "Inventory.csv", "light", async ({ page, cell, save }) => {
    const field = page.getByLabel("Go to cell")
    await field.fill("B8000000")
    await field.press("Enter")
    await cell(7999999, 1).click()
    await page.locator(".inline").fill("updated, value")
    assert.equal((await save()).end[1], "updated, value")
    assert.ok((await page.locator(".cell").count()) < 500)
  })
  await run("blank.docx", "Field notes.docx", "light", async ({ page, button, save }) => {
    const write = async (text) => {
      await page.keyboard.insertText(text)
      await page.keyboard.press("Enter")
    }
    await page.locator(".paragraph").first().click()
    await page.getByLabel("Paragraph style").selectOption("Title")
    await write("The shape of a garden")
    await write("Field notes from a summer spent observing how spaces change, one season at a time.")
    await page.getByLabel("Paragraph style").selectOption("Heading2")
    await write("A path through the meadow")
    await write(
      "We began with a single line of pale stones. By late June, fennel and chamomile had found their way into the gaps, softening the edges of the path."
    )
    await page.getByLabel("Paragraph style").selectOption("Quote")
    await write("A garden is a conversation between a plan and a place.")
    await page.getByLabel("Paragraph style").selectOption("Heading2")
    await write("Planting for the afternoon")
    await page.keyboard.insertText(
      "The west wall holds the last light of the day. Here, the lavender stays warm long after the sun has left the rest of the garden."
    )
    await screen(page, "write")
    const { model } = await save()
    assert.equal(model.paragraphs.length, 7)
    assert.equal(model.paragraphs[0].style, "Title")
    assert.equal(model.paragraphs[0].runs[0].text, "The shape of a garden")
  })
  await run("blank.pptx", "Design review.pptx", "dark", async ({ page, button, save }) => {
    await page.locator(".canvas .slide-text").nth(1).fill("In full color")
    await page.locator(".canvas .slide-text").last().fill("A study in shape and contrast")
    await page.locator(".studio").click({ position: { x: 10, y: 10 } })
    await screen(page, "slides")
    await button("Duplicate slide").click()
    await button("Add text").click()
    await page.keyboard.insertText("Another idea")
    await button("Present").click()
    await page.keyboard.press("ArrowRight")
    await page.keyboard.press("Escape")
    const { model } = await save()
    assert.equal(model.slides.length, 4)
    assert.equal(model.slides[0].shapes[4].text, "In full color")
    assert.equal(model.slides[1].shapes.at(-1).text, "Another idea")
  })
  assert.deepEqual(errors, [])
  if (process.env.INTEROP) fs.cpSync(folder, process.env.INTEROP, { recursive: true })
} finally {
  await browser.close()
  fs.rmSync(folder, { recursive: true, force: true })
}
