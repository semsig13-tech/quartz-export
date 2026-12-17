import assert from "node:assert/strict"
import { readFileSync } from "node:fs"

const source = readFileSync(new URL("../src/client.ts", import.meta.url), "utf8")
const theme = readFileSync(new URL("../themes/export-theme.xml", import.meta.url), "utf8")
const indexSource = readFileSync(new URL("../src/index.ts", import.meta.url), "utf8")
const headerImage = readFileSync(new URL("../static/header-image.png", import.meta.url))
const pkg = JSON.parse(readFileSync(new URL("../package.json", import.meta.url), "utf8"))

function pngCrc32(buffer) {
  let crc = 0xffffffff
  for (const byte of buffer) {
    crc ^= byte
    for (let bit = 0; bit < 8; bit++) crc = (crc >>> 1) ^ ((crc & 1) ? 0xedb88320 : 0)
  }
  return (crc ^ 0xffffffff) >>> 0
}

function assertValidPng(buffer, label) {
  assert.deepEqual([...buffer.subarray(0, 8)], [137, 80, 78, 71, 13, 10, 26, 10], `${label} is not a PNG`)
  let offset = 8
  let hasImageData = false
  let hasEnd = false
  while (offset < buffer.length) {
    assert.ok(offset + 12 <= buffer.length, `${label} has a truncated PNG chunk`)
    const length = buffer.readUInt32BE(offset)
    const typeAndData = buffer.subarray(offset + 4, offset + 8 + length)
    const storedCrc = buffer.readUInt32BE(offset + 8 + length)
    assert.equal(pngCrc32(typeAndData), storedCrc, `${label} has a corrupt ${typeAndData.subarray(0, 4).toString("ascii")} chunk`)
    const type = typeAndData.subarray(0, 4).toString("ascii")
    if (type === "IDAT") hasImageData = true
    if (type === "IEND") { hasEnd = true; offset += 12 + length; break }
    offset += 12 + length
  }
  assert.ok(hasImageData && hasEnd && offset === buffer.length, `${label} has an incomplete PNG structure`)
}

assert.match(theme, /family="Plumb"/)
assert.match(theme, /size="11pt"/)
assert.match(theme, /top="20mm" right="15mm" bottom="20mm" left="30mm"/)
assert.match(theme, /header-background="#808080" header-color="#FFFFFF"/)
assert.match(theme, /font-size="9pt"/)
assert.match(source, /const CORPORATE_LOGO_PNG_BASE64 = "([^"]+)"/)
assert.match(source, /async function loadHeaderImage\(url\?: string\)/)
assert.match(source, /headerImageUrl: cfg\.headerImagePath/)
assert.match(indexSource, /headerImagePath: "static\/header-image\.png"/)
assert.match(indexSource, /path\.join\(pluginRoot, "\.\.", headerImagePath\)/)
assertValidPng(headerImage, "Plugin header image")

const logoBase64 = source.match(/const CORPORATE_LOGO_PNG_BASE64 = "([^"]+)"/)?.[1]
assert.ok(logoBase64, "Corporate header logo is missing")
const logo = Buffer.from(logoBase64, "base64")
assertValidPng(logo, "Fallback header logo")

assert.match(source, /new Header\(/)
assert.match(source, /Дата формирования/)
assert.match(source, /PageNumber\.CURRENT/)
assert.match(source, /buildDocxBlob\(/)
assert.match(source, /convertDocxToPdf\(docxBlob/)
assert.match(source, /LibreOffice/)
assert.match(source, /tdoc-pdf-result/)
assert.match(source, /Скачать PDF/)
assert.ok(source.includes("quartz-export-pdf-engine/bridge.html"), "Hosted LibreOffice PDF bridge URL is missing")

assert.match(source, /maxRasterHeight = maxImageWidthPx < 600 \? 470 : 1170/)
assert.ok(source.includes('shading: figureTable ? { fill: "FFFFFF" } : isHeaderCell ? { fill: theme.tableHeader.replace("#", "") } : undefined'), "Figure cells must be white while standard header shading remains intact")
assert.match(source, /textOverrides\?\.bold/)
assert.match(source, /if \(!paragraphText && !runs\.length\) continue/)
assert.match(source, /spacing: \{ before: 0, after: 0, line: 240, lineRule: "exact" \}/)
assert.match(source, /canvas\.width \* 96 \/ 200/)
assert.match(source, /TdocFigureCaption/)
assert.ok(source.includes("new DocxMath({ children: mathParts })"), "Native Office Math generation is missing")
assert.match(source, /TdocTableHeader/)
assert.match(source, /headingStyleRange: "1-6"/)
assert.match(source, /HeadingLevel\.HEADING_5/)
assert.match(source, /HeadingLevel\.HEADING_6/)
assert.match(source, /effectiveLevel <= 6/)
assert.match(source, /Math.max\(1, Math.floor\(612 \* cellWidth \/ 100\)\)/)
assert.ok(pkg.dependencies.docx, "DOCX generation dependency is missing")

for (const removedField of ["Наименование документа", "Наименование продукта", "Обозначение документа", "Версия документа"]) {
  assert.ok(!source.includes(removedField), `Legacy header field remains: ${removedField}`)
}

assert.match(source, /tableHeader: !figureTable && tr === tableRows\[0\]/, "Standard table header rows must repeat across pages")
assert.match(source, /shading: figureTable \? \{ fill: "FFFFFF" \} : isHeaderCell \? \{ fill: theme\.tableHeader/, "Figure-specific white fill must not alter ordinary table headers")
assert.match(source, /const cellStyle = containsImage \? "TdocImage"/, "Images in table cells must use non-clipping image paragraph style")
assert.ok(source.includes('.replace(/[🔴🟠🟡🟢🔵🟣⚫⚪🟤]/gu, "")'), "Markdown editorial circle markers must be omitted")
assert.match(source, /new ExternalHyperlink\(\{ link: externalHref/, "Non-exported heading links must remain external links")

assert.match(source, /return \/\^\(\?:Рис\(\?:унок\)\?\\s\*\\\.\?\\s\*\)\\d\+\\b\/i\.test\(text\)/, "Figure captions must accept normal whitespace and punctuation")
assert.match(source, /pageNumbers: \(body, context\) => \{[\s\S]*?repairPageReferenceFieldsInBody\(body\)[\s\S]*?estimatePageNumbersWith\(\{ guess: true \}\)\(body, context\)/, "TOC PAGEREF fields must be repaired before page estimation")
assert.match(source, /stylesWithLevels: \[new StyleLevel\("TdocDocumentTitle", 1\)\]/, "Document titles must be included in the automatic TOC")
assert.match(source, /beginDirty: false/, "TOC must not trigger an external-field update prompt")
assert.match(source, /renderPdfProgress\(previewWindow, "Загружаем шаблон оформления и подготавливаем экспорт…"\)/, "PDF progress must start immediately after opening the preview tab")
assert.match(source, /function normalizeSlug\(value: string\)[\s\S]*?normalize\("NFC"\)/, "Internal link slugs must be safely decoded and Unicode-normalized")
assert.match(source, /const basePath = manifestBasePath \?/, "Unresolved links must preserve the portal base path")
assert.match(source, /applyFigureHeaderMathColor/, "Table-header math must be post-processed for white bold formatting")
assert.match(source, /function normalizeComplexFieldRuns\(parsed: XMLDocument, wNs: string\)/, "TOC and PAGEREF complex fields must be normalized into Word-compatible runs")
assert.match(source, /normalizeComplexFieldRuns\(parsed, wNs\)/, "DOCX XML post-processing must normalize complex field runs")
assert.match(source, /color\.setAttributeNS\(wNs, w\("val"\), "FFFFFF"\)/, "Table-header Office Math must be white")
assert.match(source, /bold\.setAttributeNS\(wNs, w\("val"\), "1"\)/, "Table-header Office Math must be bold")

assert.match(source, /let nextBookmarkNumericId = 0/, "Bookmark numeric IDs must be allocated document-wide")
assert.match(source, /function uniqueBookmark\([\s\S]*?numericId = \+\+nextBookmarkNumericId/, "Every bookmark pair must use a unique numeric ID")
assert.match(source, /function bookmarkToken\([\s\S]*?replace\(\/\[\^A-Za-z0-9\]\/g, ""\)/, "Bookmark names must use Word-safe characters")
assert.match(source, /headingOccurrences\.get\(baseAnchor\)/, "Repeated heading names must receive distinct bookmark IDs")
assert.match(source, /if \(included && anchorExists\) return "#" \+ anchor/, "Included targets must resolve to document bookmarks")
assert.match(source, /return new URL\(resolved\.url, location\.origin\)\.href/, "Excluded targets must resolve to their portal page")
assert.match(source, /targetContainsAnchor\(resolved, heading\)/, "Heading and block bookmark existence must be checked before internal linking")
assert.match(source, /const normalizedPath = normalizeSlug\(absolutePath \? path : base \+ path\)/, "Unresolved relative links must resolve from the source note folder")


assert.match(theme, /level="1"[^>]*indent="0pt"/, "Heading 1 must have no left indent")
assert.match(theme, /level="2"[^>]*indent="0pt"/, "Heading 2 must align with Heading 1")
assert.match(theme, /level="3"[^>]*indent="18pt"/, "Heading 3 must be indented")
assert.match(theme, /level="4"[^>]*indent="36pt"/, "Heading 4 must be indented progressively")
assert.match(theme, /level="5"[^>]*indent="54pt"/, "Heading 5 must be indented progressively")
assert.match(theme, /level="6"[^>]*indent="72pt"/, "Heading 6 must be indented progressively")
assert.match(source, /safeExternalHref\(/, "External DOCX hyperlinks must be sanitized")
assert.match(source, /event\.origin !== PDF_ENGINE_ORIGIN/, "PDF bridge responses must be checked against the engine origin")
assert.match(source, /parentOrigin=\$\{encodeURIComponent\(location\.origin\)\}/, "The portal origin must be passed explicitly to the PDF bridge")
assert.match(source, /postMessage\(\{ type: "tdoc-pdf-convert"[^\n]+PDF_ENGINE_ORIGIN/, "PDF conversion requests must target the engine origin")
assert.match(source, /function renderPdfProgress/, "PDF export must show dynamic progress")
assert.match(source, /previewWindow\.document\.write\(html\)/, "PDF preview must replace the progress page with the final PDF view")
assert.match(source, /style: "TdocDocumentTitle"/, "Document title must not consume a heading outline level")
assert.match(source, /headingStyleRange: "1-6"/, "The table of contents must include all six heading levels")
assert.doesNotMatch(source, /features:\s*\{\s*updateFields:\s*true\s*\}/, "Word must not automatically prompt to update external fields")
assert.match(source, /getElementsByTagNameNS\(wNs, "updateFields"\)/, "DOCX post-processing must remove automatic field updates from settings.xml")

console.log("Corporate DOCX/PDF template checks passed.")

assert.match(source, /const columnDemand = Array\(columnCount\)\.fill\(1\)/, "Formula columns must receive width based on their expression length")
assert.match(source, /new MathRun\(\{ text, style: "bold"/, "Math in table headers must be bold")
assert.match(source, /const toolbarContainer = sharedHeader \?\? document\.querySelector<HTMLElement>\("header"\)/, "The export row must attach to the shared Quartz header, not an individual flex-component")
assert.match(source, /document\.addEventListener\("nav", remountAfterNavigation\)/, "The export toolbar must be restored explicitly after Quartz SPA navigation")
assert.match(source, /requestAnimationFrame\(\(\) => mountButton\(button, cfg\.toolbarSelector\)\)/, "The export toolbar must remount after the new page DOM is patched")
assert.match(source, /Mounting the export row[\s\S]*?narrow width/, "The toolbar test must guard against mounting inside a narrow individual control wrapper")
assert.doesNotMatch(source, /const toolbarContainer = toolbarGroup/, "An individual .flex-component must never be used as the toolbar container")
assert.match(source, /#tdoc-export-button span\{display:none !important\}/, "The mobile toolbar must hide the text label and use the compact icon-only control")
assert.match(source, /flex-wrap:nowrap !important/, "The mobile toolbar must keep all controls on one row")
assert.match(indexSource, /enablePdfExport: options\.enablePdfExport/, "PDF activation must be passed from quartz.config.yaml to the browser client")
assert.match(indexSource, /enableDocxExport: options\.enableDocxExport/, "DOCX activation must be passed from quartz.config.yaml to the browser client")
assert.match(source, /plainMathInTables = false/, "PDF table formula fallback must be explicitly scoped")
assert.match(source, /plainPdfTableMath = plainMathInTables/, "Only table math in PDF mode may use the baseline-safe text fallback")
assert.match(source, /line: 360, lineRule: "atLeast"/, "The header logo paragraph must reserve enough vertical space")
assert.match(source, /width: 115, height: 18\.35/, "The header logo must preserve its source aspect ratio")

assert.match(source, /function isFigureCaptionCell\(cell: Element\)/, "Figure tables must be detected from explicit caption cells")
assert.match(source, /\.some\(isFigureCaptionCell\)/, "Tables with images but no numbered figure caption must remain standard tables")
