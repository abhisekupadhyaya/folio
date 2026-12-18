const { readFileSync } = require("node:fs")
const { zipSync, unzipSync } = require("fflate")

// Build small documents from the public blank templates at test time.
module.exports = function colors(ext) {
  const parts = unzipSync(readFileSync("templates/blank." + ext))
  const replace = (file, before, after) => {
    const xml = Buffer.from(parts[file]).toString()
    if (!xml.includes(before)) throw Error("Missing template anchor in " + file)
    parts[file] = Buffer.from(xml.replace(before, after))
  }
  const theme = (ext === "xlsx" ? "xl" : "ppt") + "/theme/theme1.xml"
  replace(theme, "4F81BD", "FF0000")
  replace(theme, "C0504D", "008000")
  replace(theme, 'lastClr="FFFFFF"', 'lastClr="FAFBFC"')
  if (ext === "xlsx") {
    const ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    parts["xl/styles.xml"] = Buffer.from(`<styleSheet ${ns}>
      <fonts count="2"><font><color theme="1"/></font><font><b/><color theme="0"/></font></fonts>
      <fills count="4"><fill><patternFill/></fill><fill><patternFill patternType="gray125"/></fill>
        <fill><patternFill patternType="solid"><fgColor theme="4" tint="-0.5"/></patternFill></fill>
        <fill><patternFill patternType="solid"><fgColor rgb="00345678"/></patternFill></fill>
      </fills>
      <borders count="2"><border/><border><bottom style="medium"><color indexed="0"/></bottom></border></borders>
      <cellStyleXfs count="1"><xf fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
      <cellXfs count="3"><xf fontId="0" fillId="0" borderId="0"/><xf fontId="1" fillId="2" borderId="1"/><xf fontId="0" fillId="3" borderId="0"/></cellXfs>
      <dxfs count="1"><dxf><font><color rgb="FF102030"/></font><fill><patternFill><bgColor theme="5" tint="0.5"/></patternFill></fill></dxf></dxfs>
      <colors><indexedColors><rgbColor rgb="FF112233"/></indexedColors></colors>
    </styleSheet>`)
    parts["xl/worksheets/sheet1.xml"] = Buffer.from(`<worksheet ${ns}>
      <cols><col min="4" max="4" style="2"/></cols>
      <sheetData>
        <row r="1"><c r="A1" s="1" t="inlineStr"><is><t>Count</t></is></c><c r="B1" s="2"/></row>
        <row r="2"><c r="A2"><v>3</v></c><c r="B2" s="1"><f>A2*2</f><v>6</v></c></row>
        <row r="3" s="1" customFormat="1"/>
      </sheetData>
      <conditionalFormatting sqref="B2:B10"><cfRule type="cellIs" operator="greaterThan" priority="1" dxfId="0"><formula>5</formula></cfRule></conditionalFormatting>
    </worksheet>`)
  } else {
    const master = "ppt/slideMasters/slideMaster1.xml",
      layout = "ppt/slideLayouts/slideLayout7.xml"
    const tree = "</p:spTree>"
    const art = `<p:sp><p:nvSpPr><p:cNvPr id="101" name="Square"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="127000" cy="127000"/></a:xfrm>
      <a:prstGeom prst="rect"/><a:solidFill><a:schemeClr val="accent2"><a:alpha val="50000"/></a:schemeClr></a:solidFill></p:spPr></p:sp>`
    replace(master, tree, art + tree)
    replace(layout, tree, art.replace('x="0"', 'x="254000"') + tree)
    parts["ppt/slides/slide1.xml"] =
      Buffer.from(`<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
        <p:grpSp><p:nvGrpSpPr><p:cNvPr id="2" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
        <p:grpSpPr><a:xfrm><a:off x="1270000" y="1270000"/><a:ext cx="5080000" cy="1270000"/>
        <a:chOff x="0" y="0"/><a:chExt cx="2540000" cy="635000"/></a:xfrm></p:grpSpPr>
        <p:sp><p:nvSpPr><p:cNvPr id="3" name="Label"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="127000" y="0"/><a:ext cx="2540000" cy="635000"/></a:xfrm>
        <a:prstGeom prst="roundRect"/><a:ln w="25400"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:ln></p:spPr>
        <p:style><a:lnRef idx="0"/><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"/><a:fontRef idx="minor"/></p:style>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></a:defRPr></a:pPr>
        <a:r><a:t>One </a:t></a:r><a:r><a:rPr><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="50000"/><a:lumOff val="50000"/></a:schemeClr></a:solidFill>
        <a:highlight><a:srgbClr val="FFFF00"/></a:highlight></a:rPr><a:t>Two</a:t></a:r></a:p></p:txBody></p:sp>
        </p:grpSp>
      </p:spTree></p:cSld>
      <p:clrMapOvr><a:overrideClrMapping bg1="lt1" tx1="dk1" accent1="accent2"/></p:clrMapOvr>
    </p:sld>`)
  }
  return zipSync(parts)
}
