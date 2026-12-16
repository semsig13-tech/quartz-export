import assert from "node:assert/strict"
import { readFileSync } from "node:fs"

const source = readFileSync(new URL("../src/client.ts", import.meta.url), "utf8")
const theme = readFileSync(new URL("../themes/export-theme.xml", import.meta.url), "utf8")
const pkg = JSON.parse(readFileSync(new URL("../package.json", import.meta.url), "utf8"))

assert.match(theme, /family="Plumb"/)
assert.match(theme, /size="11pt"/)
assert.match(theme, /top="20mm" right="15mm" bottom="20mm" left="30mm"/)
assert.match(theme, /header-background="#808080" header-color="#FFFFFF"/)
assert.match(theme, /font-size="9pt"/)
assert.match(source, /const CORPORATE_LOGO_PNG_BASE64 = "([^"]+)"/)

const logoBase64 = source.match(/const CORPORATE_LOGO_PNG_BASE64 = "([^"]+)"/)?.[1]
assert.ok(logoBase64, "Corporate header logo is missing")
const logo = Buffer.from(logoBase64, "base64")
assert.deepEqual([...logo.subarray(0, 8)], [137, 80, 78, 71, 13, 10, 26, 10], "Header logo is not a valid PNG")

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
assert.match(source, /pageNumbers: estimatePageNumbersWith\(\{ guess: true \}\)/, "TOC page references must be estimated before PDF conversion")
assert.match(source, /renderPdfProgress\(previewWindow, "Загружаем шаблон оформления и подготавливаем экспорт…"\)/, "PDF progress must start immediately after opening the preview tab")
assert.match(source, /function normalizeSlug\(value: string\)[\s\S]*?normalize\("NFC"\)/, "Internal link slugs must be safely decoded and Unicode-normalized")
assert.match(source, /const basePath = manifestBasePath \?/, "Unresolved links must preserve the portal base path")
assert.match(source, /applyFigureHeaderMathColor/, "Table-header math must be post-processed for white bold formatting")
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

assert.match(source, /function isFigureCaptionCell\(cell: Element\)/, "Figure tables must be detected from explicit caption cells")
assert.match(source, /\.some\(isFigureCaptionCell\)/, "Tables with images but no numbered figure caption must remain standard tables")
