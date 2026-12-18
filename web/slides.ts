import { type Deck, type Shape, type Slide, type Align, mappedOffset } from "../src/model"
import {
  bar,
  stage,
  foot,
  el,
  div,
  button,
  divider,
  spacer,
  input,
  edit,
  bindKey,
  toast,
  resize,
  icon,
  lifetime,
} from "./ui"

let current = 0
export function slides(model: Deck) {
  const { slides, width, height } = model
  current = Math.min(current, slides.length - 1)
  let selected: Shape | undefined,
    scale = 1,
    presenting = false
  const thumbs = div("thumbs"),
    controls = div("reorder"),
    sidebar = div("slide-list", thumbs, controls)
  const canvas = div("canvas"),
    studio = div("studio", canvas),
    inspector = div("inspector")
  const counter = el("span"),
    percent = el("span")
  const prev = () => jump(current - 1),
    next = () => jump(current + 1)
  stage.classList.add("deck")
  stage.append(sidebar, studio, inspector)
  foot.append(
    button("ChevronLeft", "Previous slide", prev),
    counter,
    button("ChevronRight", "Next slide", next),
    spacer(),
    percent,
    el("small", "badge", "PPTX")
  )
  const page = () => slides[current]
  function commit(label: string) {
    edit([["deck", slides]], label)
    mini(current)
  }
  function jump(i: number) {
    current = Math.max(0, Math.min(slides.length - 1, i))
    selected = undefined
    draw()
    thumbs.children[current]?.scrollIntoView({ block: "nearest" })
  }
  function move(direction: number) {
    const to = current + direction
    if (to < 0 || to >= slides.length) return
    slides.splice(to, 0, ...slides.splice(current, 1))
    current = to
    commit("Reorder slides")
    jump(to)
  }
  function insert(duplicate: boolean) {
    const slide: Slide = duplicate
      ? structuredClone(page())
      : { ref: -1, background: "#ffffff", shapes: [] }
    slides.splice(++current, 0, slide)
    commit(duplicate ? "Duplicate slide" : "Add slide")
    jump(current)
  }
  function remove() {
    if (selected) {
      page().shapes = page().shapes.filter((s) => s !== selected)
      selected = undefined
      commit("Remove object")
      draw()
    } else {
      if (slides.length === 1) return toast("Keep at least one slide.")
      slides.splice(current, 1)
      current = Math.min(current, slides.length - 1)
      commit("Remove slide")
      jump(current)
    }
  }
  function add(kind: Shape["kind"], image?: string) {
    const [r, g, b] = page()
      .background.match(/#[a-f0-9]{6}/i)?.[0]
      .slice(1)
      .match(/../g)
      ?.map((v) => parseInt(v, 16)) ?? [255, 255, 255]
    const dark = 0.299 * r + 0.587 * g + 0.114 * b < 135
    const shape: Shape = {
      id: Math.min(-1, ...page().shapes.map((s) => s.id - 1)),
      kind,
      x: width * 0.24,
      y: height * 0.32,
      w: width * (kind === "text" ? 0.48 : 0.28),
      h: height * (kind === "text" ? 0.15 : 0.34),
      text: kind === "text" ? "New text" : "",
      size: 30,
      align: "left",
      italic: false,
      bold: false,
      fill: kind === "text" || image ? "transparent" : "#96dec7",
      color: kind === "text" && dark ? "#ffffff" : "#172037",
      image,
    }
    selected = shape
    page().shapes.push(shape)
    commit("Add " + kind)
    draw()
    if (kind === "text") {
      const node = canvas.querySelector<HTMLElement>(".chosen .slide-text")!
      node.focus()
      window.getSelection()?.selectAllChildren(node)
    }
  }
  const picker = input("Choose image", "", "file")
  picker.accept = "image/png,image/jpeg"
  picker.hidden = true
  picker.onchange = () => {
    const file = picker.files?.[0]
    if (!file) return
    if (file.size > 2_000_000 || !["image/jpeg", "image/png"].includes(file.type))
      return toast("Choose a JPEG or PNG image under 2 MB.")
    const reader = new FileReader()
    reader.onload = () => add("image", String(reader.result))
    reader.readAsDataURL(file)
    picker.value = ""
  }
  function present() {
    presenting = !presenting
    selected = undefined
    stage.classList.toggle("present", presenting)
    draw()
  }
  bar.append(
    button("Plus", "New slide", () => insert(false), "Slide"),
    button("CopyPlus", "Duplicate slide", () => insert(true)),
    divider(),
    button("Type", "Add text", () => add("text"), "Text"),
    button("Square", "Add rectangle", () => add("rect")),
    button("Circle", "Add ellipse", () => add("ellipse")),
    button("Image", "Insert image", () => picker.click(), "Image"),
    picker,
    divider(),
    button("Trash2", "Delete selected object or slide", remove),
    spacer(),
    button("PanelRight", "Properties", () => inspector.classList.toggle("expand")),
    button("Play", "Present", present, "Present", "primary")
  )
  controls.append(
    button("ChevronUp", "Move slide up", () => move(-1)),
    button("ChevronDown", "Move slide down", () => move(1))
  )
  const overlay = div(
    "present-tools",
    button("ChevronLeft", "Previous", prev),
    button("ChevronRight", "Next", next),
    button("X", "Exit presentation", present)
  )
  stage.append(overlay)
  function prop(label: string, node: HTMLElement) {
    const wrapper = el("label", "prop")
    wrapper.append(el("span", "", label), node)
    return wrapper
  }
  function tint(label: string, value: string, apply: (value: string) => void) {
    const c = input(label, value.match(/#[a-f0-9]{6}/i)?.[0] ?? "#ffffff", "color")
    c.onchange = () => {
      apply(c.value)
      commit("Change color")
      draw()
    }
    return prop(label, c)
  }
  function properties() {
    const obj = selected
    inspector.replaceChildren(el("small", "eyebrow", obj ? "Object" : "Slide " + (current + 1)))
    if (!obj) {
      inspector.append(
        tint("Background", page().background, (v) => {
          page().background = v
          delete page().backdrop
        }),
        el("p", "", "Select text to edit it. Drag the grip above a selection to move it.")
      )
      return
    }
    const change = (attrs: Partial<Shape>) => {
      Object.assign(obj, attrs)
      for (const span of obj.spans ?? []) {
        if (attrs.size !== undefined) span.size = attrs.size
        if (attrs.italic !== undefined) span.italic = attrs.italic
        if (attrs.bold !== undefined) span.bold = attrs.bold
      }
      commit("Format object")
      draw()
    }
    if (obj.kind !== "image") {
      if (obj.kind === "text" || obj.text) {
        const size = input("Font size", String(obj.size), "number")
        size.min = "6"
        size.max = "250"
        size.onchange = () => change({ size: Math.min(250, Math.max(6, +size.value || 20)) })
        inspector.append(
          prop("Size", size),
          div(
            "button-row",
            button("Bold", "Bold", () => change({ bold: !obj.bold }), "", obj.bold ? "active" : ""),
            button(
              "Italic",
              "Italic",
              () => change({ italic: !obj.italic }),
              "",
              obj.italic ? "active" : ""
            ),
            ...(["left", "center", "right"] as Align[]).map((align, i) =>
              button(
                (["AlignLeft", "AlignCenter", "AlignRight"] as const)[i],
                "Align " + align,
                () => change({ align }),
                "",
                obj.align === align ? "active" : ""
              )
            )
          ),
          tint("Text", obj.color, (v) => {
            obj.color = v
            for (const span of obj.spans ?? []) span.color = v
          })
        )
      }
      inspector.append(
        tint("Fill", obj.fill, (v) => {
          obj.fill = v
          delete obj.image
          delete obj.imageCrop
        })
      )
      if (obj.fill !== "transparent")
        inspector.append(button(null, "Clear fill", () => change({ fill: "transparent" }), "Clear fill"))
    }
    inspector.append(el("small", "eyebrow", "Position & size"))
    for (const k of ["x", "y", "w", "h"] as const) {
      const f = input(k.toUpperCase(), String(Math.round(obj[k])), "number")
      f.onchange = () =>
        change({
          [k]: Math.max(
            k === "x" || k === "y" ? 0 : 10,
            Math.min(k === "x" || k === "w" ? width : height, +f.value || 0)
          ),
        })
      inspector.append(prop({ x: "Left", y: "Top", w: "Width", h: "Height" }[k], f))
    }
    inspector.append(button("Trash2", "Remove object", remove, "Remove"))
  }
  function geometry(node: HTMLElement, s: Shape) {
    Object.assign(node.style, {
      left: s.x + "px",
      top: s.y + "px",
      width: s.w + "px",
      height: s.h + "px",
    })
  }
  function choose(node: HTMLElement, s: Shape) {
    selected = s
    canvas.querySelector(".chosen")?.classList.remove("chosen")
    node.classList.add("chosen")
    properties()
  }
  function drag(node: HTMLElement, s: Shape, e: PointerEvent, resize: boolean) {
    e.preventDefault()
    e.stopPropagation()
    choose(node, s)
    const { x, y, w, h } = s
    const move = (ev: PointerEvent) => {
      const dx = (ev.clientX - e.clientX) / scale,
        dy = (ev.clientY - e.clientY) / scale
      if (resize) {
        s.w = Math.max(12, Math.min(width - x, w + dx))
        s.h = Math.max(12, Math.min(height - y, h + dy))
      } else {
        s.x = Math.max(0, Math.min(width - w, x + dx))
        s.y = Math.max(0, Math.min(height - h, y + dy))
      }
      geometry(node, s)
    }
    window.addEventListener("pointermove", move, { signal: lifetime() })
    window.addEventListener(
      "pointerup",
      () => {
        window.removeEventListener("pointermove", move)
        if (s.x !== x || s.y !== y || s.w !== w || s.h !== h)
          commit(resize ? "Resize object" : "Move object")
        properties()
      },
      { once: true, signal: lifetime() }
    )
  }
  function textColor(node: HTMLElement, value: string) {
    if (value.includes("gradient(")) {
      node.style.backgroundImage = value
      node.style.backgroundClip = "text"
      node.style.color = "transparent"
      node.style.caretColor = value.match(/#[a-f0-9]{6}/i)?.[0] ?? "auto"
    } else node.style.color = value
  }
  function object(s: Shape, interactive: boolean) {
    const node = div("object " + s.kind)
    geometry(node, s)
    Object.assign(node.style, {
      transform: s.rotate ? "rotate(" + s.rotate + "deg)" : "",
      color: s.color,
      fontSize: s.size + "px",
      fontWeight: s.bold ? "700" : "400",
      fontStyle: s.italic ? "italic" : "normal",
      textAlign: s.align,
    })
    const surface = div("shape-surface")
    surface.style.background = s.fill
    if (s.clip) surface.style.clipPath = s.clip
    if (s.radius) surface.style.borderRadius = s.radius
    if (s.stroke) {
      const edge = s.stroke.width + "px " + (s.stroke.dash ? "dashed" : "solid") + " " + s.stroke.color
      if (s.h === 0) surface.style.borderTop = edge
      else surface.style.border = edge
    }
    if (s.image) {
      const img = el("img"),
        src = model.media[s.image] ?? s.image
      if (src.startsWith("data:image/")) img.src = src
      if (s.imageCrop) {
        const [left, top, right, bottom] = s.imageCrop
        const w = 1 - left - right,
          h = 1 - top - bottom
        if (w > 0 && h > 0)
          Object.assign(img.style, {
            position: "absolute",
            left: (-left * 100) / w + "%",
            top: (-top * 100) / h + "%",
            width: 100 / w + "%",
            height: 100 / h + "%",
          })
      }
      img.alt = "Embedded picture"
      surface.append(img)
    }
    node.append(surface)
    for (const cell of s.table ?? []) node.append(object(cell, false))
    const text = div("slide-text")
    if (s.inset) text.style.padding = s.inset.map((n) => n + "px").join(" ")
    if (s.anchor === "ctr" || s.anchor === "b")
      text.style.alignContent = s.anchor === "ctr" ? "center" : "end"
    if (s.spans?.length) {
      let cursor = 0
      for (const span of s.spans) {
        text.append(s.text.slice(cursor, span.start))
        const run = el("span", "", s.text.slice(span.start, span.end))
        Object.assign(run.style, {
          fontSize: span.size + "px",
          fontWeight: span.bold ? "700" : "400",
          fontStyle: span.italic ? "italic" : "normal",
          textDecoration: span.underline ? "underline" : "none",
          backgroundColor: span.highlight ?? "",
        })
        textColor(run, span.color)
        text.append(run)
        cursor = span.end
      }
      text.append(s.text.slice(cursor))
    } else {
      text.textContent = s.text
      textColor(text, s.color)
    }
    if (s.text || s.kind === "text") node.append(text)
    if (s.locked) node.classList.add("decoration")
    if (interactive && !s.locked) {
      if (s === selected) node.classList.add("chosen")
      const grip = div("grip", icon("GripHorizontal", 18)),
        handle = div("handle")
      node.append(grip, handle)
      grip.onpointerdown = (e) => drag(node, s, e, false)
      handle.onpointerdown = (e) => drag(node, s, e, true)
      node.onpointerdown = (e) => {
        e.stopPropagation()
        if (text.contains(e.target as Node)) choose(node, s)
        else drag(node, s, e, false)
      }
      text.contentEditable = "plaintext-only"
      text.spellcheck = false
      text.oninput = () => {
        const updated = text.innerText
        if (s.spans) {
          const map = mappedOffset(s.text, updated)
          for (const span of s.spans) {
            span.start = map(span.start)
            span.end = map(span.end)
          }
        }
        s.text = updated
        commit("Edit slide text")
      }
    }
    return node
  }
  function scene(target: HTMLElement, slide: Slide, interactive: boolean) {
    target.style.background = slide.background
    if (slide.backdrop) {
      const src = model.media[slide.backdrop]
      if (src?.startsWith("data:image/")) {
        target.style.backgroundImage = 'url("' + src + '")'
        target.style.backgroundSize = "100% 100%"
      }
    }
    target.replaceChildren(
      ...(slide.decorations ?? []).map((s) => object(s, false)),
      ...slide.shapes.map((s) => object(s, interactive))
    )
  }
  function mini(idx: number) {
    const target = thumbs.children[idx] as HTMLElement | undefined
    if (!target) return
    const frame = div("mini-frame")
    scene(frame, slides[idx], false)
    Object.assign(frame.style, {
      width: width + "px",
      height: height + "px",

      transform: "scale(" + 112 / width + ")",
    })
    const thumb = div("mini", frame)
    thumb.style.height = height * (112 / width) + "px"
    target.replaceChildren(el("span", "", String(idx + 1)), thumb)
  }
  function fit() {
    const margin = presenting ? 0 : 70
    scale = Math.max(
      0.05,
      Math.min((studio.clientWidth - margin) / width, (studio.clientHeight - margin) / height)
    )
    canvas.style.transform = "translate(-50%,-50%) scale(" + scale + ")"
    percent.textContent = Math.round(scale * 100) + "%"
  }
  function draw() {
    scene(canvas, page(), !presenting)
    Object.assign(canvas.style, {
      width: width + "px",
      height: height + "px",
    })
    counter.textContent = "Slide " + (current + 1) + " of " + slides.length
    thumbs.replaceChildren(
      ...slides.map((_, i) =>
        button(null, "Slide " + (i + 1), () => jump(i), "", i === current ? "active" : "")
      )
    )
    slides.forEach((_, i) => mini(i))
    properties()
    fit()
  }
  studio.onpointerdown = () => {
    if (!presenting) {
      selected = undefined
      canvas.querySelector(".chosen")?.classList.remove("chosen")
      properties()
    }
  }
  studio.onclick = () => {
    if (presenting) next()
  }
  bindKey((e) => {
    if (e.key === "Escape") {
      if (presenting) present()
      else {
        selected = undefined
        draw()
      }
      return
    }
    if ((e.target as HTMLElement).isContentEditable || e.target instanceof HTMLInputElement) return
    if (e.key === "ArrowLeft" || e.key === "PageUp") prev()
    if (e.key === "ArrowRight" || e.key === "PageDown" || (presenting && e.key === " ")) next()
    if (!presenting && e.key === "Delete" && selected) remove()
  })
  draw()
  resize(studio, fit)
}
