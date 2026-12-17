import { marked } from "marked"
import {
  Document, Packer, Paragraph, TextRun, HeadingLevel,
  ImageRun, Table, TableRow, TableCell, WidthType, BorderStyle, TableOfContents,
  ExternalHyperlink, InternalHyperlink, Bookmark, BookmarkStart, BookmarkEnd,
  Header, PageNumber, StyleLevel,
} from "docx"
import katex from "katex"
import { Math as DocxMath, MathRun, MathFraction, MathRadical } from "docx/math"
import { estimatePageNumbersWith } from "docx/layout"
import JSZip from "jszip"

declare global {
  interface Window {
    __TDOC_EXPORT_CONFIG__?: {
      manifestPath: string
      iconPath: string
      iconPathLight?: string
      iconPathDark?: string
      toolbarSelector: string
      explorerSelector: string
      buttonLabel: string
      customCss?: string
      themeXml?: string
      mathCss?: string
      headerImagePath?: string
      enablePdfExport?: boolean
      enableDocxExport?: boolean
    }
  }
}

type Doc = { slug: string; title: string; displayName?: string; folderNames?: string[]; folder: string; markdown: string; url: string; isIndex?: boolean; isDraft?: boolean; noteOrder?: number; folderOrder?: number }
type LinkContext = { selectedSlugs: Set<string>; bySlug: Map<string, Doc> }
type Manifest = { version: 1; generatedAt: string; siteBaseUrl: string; documents: Doc[] }
type ExportOptions = { images: boolean; toc: boolean; headerImageUrl?: string }
type Theme = {
  margins: [number, number, number, number]
  headerDistance: number
  font: string
  fontSize: string
  color: string
  bodyFirstLine: number
  bodyAfter: number
  bodyLine: number
  figureCaptionBefore: number
  figureCaptionAfter: number
  figureCaptionSize: string
  tableCaptionBefore: number
  tableCaptionAfter: number
  tableCaptionSize: string
  tableFontSize: string
  tableHeaderColor: string
  headerFontSize: string
  headerLabel: string
  headings: Map<number, { size?: string; color?: string; before?: string; after?: string; indent?: string }>
  tableBorder: string
  tableHeader: string
  tablePadding: string
}

const CORPORATE_LOGO_PNG_BASE64 = "iVBORw0KGgoAAAANSUhEUgAAAF4AAAAPCAYAAABtAHg8AAADQ0lEQVR4nO2WSW8bNxSAvzec0SzabcmLHLiOEXS7tCh67z/oj+2/6HLpoWjQxoHtWLEUjUb7MsMZsofYroE6sAsU0aH6LiQeH4nH7/BIsdZatnx0nE0X8H9lK35DbMVviK34DeH+m2RjLSKCsQZjLCJ/x11H4dwGtjzKg+L70wnnyYDA9fBdj5e9LtoUHNV3+O36Db7rsVuu0J2MMMbyzfEJf/SveR2/4/uvvuXrZ58AkOaal723LLOMLw6PmKyWdEcJtTDktL1PbzLmMonxXZfDepN5uma2XhGVfHbKFd6OR3QaTQBeDfp8vt+hEgRcJjGrLKMehhw1dnEdhzfjIb3JmJ2owkmrTeiVAIjnM5LFnDTXrLSmGgQc1pt0RwlZkbNfq1MLIn6+OKMehLSrNRZpynS9JCr5NKMyrqP4vdfleWuP8XLBSmeEXolmVOZqnPCsuYsArwd9XuwdcD4cUA8jHBGOd1pU/OBp4n88f8UPv/7Cd59+yWlrj58uzmiVqyhxOBu847S1R24M4+WCVqVG6JVoV2u4StEIo7tzSsolzTXJYsZoueBs0KekXHrTMdbCSmdcjYZEvo+IsEhTclPQjMoAXCYxaa7pNHaIZ1POXY/Rck6W59TDiIsk5nwY02k06U8nuI5Dd5xgsXx20EEQFllKspyzzDKm6xXVdcBsvQYsVT/kz/41x7stLpOYdqVG4HkMF3Pi+YxaEOK7Hq1Klf50wov2AfF8hrWWRlgGhMthjC4KjhpNBvMZ7WqNq1HCWmscEfaq9QfFy4f+8VmRk2pNYQ2CIDdt5LaliIC6mVtAfaDNrHRGfzqh7PukWqMcxUpnd+f5rssyywg8DyWCsRZHhDTP8ZRCOe+focJYSq5irTWeUkzXK8qlgCzX1MKIehgxmE0pjCE3BZ5SGGvvRnvTJj1HYbAUhSEtckrKRTmCIBTWAGAtlJRiqTM69Sa96ZjCGFyl0HlO5PvkhQEsIGS5Jir5WKAwBRZwRFhlGcpxONltP138f4mxFrkpE8BiEeTeusER58G1+9yPmnt5Iu9n1loeu4yIwFPybup1RMiNQW73PpL/UPyhfR9F/JZ/sv1Oboit+A2xFb8htuI3xF8VsY6uNmQsCQAAAABJRU5ErkJggg=="

let manifestBasePath = ""

// docx's Bookmark wrapper has historically allocated its numeric w:id per instance,
// which can make every bookmark pair collide. Allocate ids across the whole DOCX.
let nextBookmarkNumericId = 0
function uniqueBookmark(options: { id: string; children: any[] }): Bookmark {
  const numericId = ++nextBookmarkNumericId
  // Keep the actual docx Bookmark class: Paragraph expects a BuilderElement,
  // not a plain object. Replace only its range markers to use document-wide IDs.
  const bookmark = new Bookmark(options)
  Object.assign(bookmark, {
    start: new BookmarkStart(options.id, numericId),
    end: new BookmarkEnd(numericId),
  })
  return bookmark
}
const config = window.__TDOC_EXPORT_CONFIG__
if (config) void boot(config).catch(err => console.warn("TDOC Export disabled; site remains available.", err))

async function boot(cfg: NonNullable<typeof config>) {
  if (cfg.enablePdfExport === false && cfg.enableDocxExport === false) return
  if (document.getElementById("tdoc-export-button")) return

  // The export control must remain visible even if the manifest or optional
  // stylesheets fail to load. Fetch the document index only after a click.
  injectStyles()
  const button = document.createElement("button")
  button.id = "tdoc-export-button"
  button.type = "button"
  button.className = "tdoc-export-trigger"
  button.title = "Экспортировать документы"
  const icon = document.createElement("img")
  icon.alt = ""
  const updateIconForTheme = () => {
    const theme = document.documentElement.getAttribute("saved-theme")
    icon.src = theme === "dark" ? (cfg.iconPathDark ?? cfg.iconPath) : (cfg.iconPathLight ?? cfg.iconPath)
  }
  updateIconForTheme()
  icon.onerror = () => { icon.remove() }
  document.addEventListener("themechange", updateIconForTheme)
  const label = document.createElement("span")
  label.textContent = cfg.buttonLabel
  button.append(icon, label)
  button.addEventListener("click", async () => {
    button.disabled = true
    try {
      const response = await fetch(cfg.manifestPath)
      if (!response.ok) throw new Error(`Не удалось загрузить индекс документов: ${response.status}`)
      const manifest = await response.json() as Manifest
      try {
        const baseUrl = manifest.siteBaseUrl.startsWith("http")
          ? manifest.siteBaseUrl
          : "https://" + manifest.siteBaseUrl
        manifestBasePath = new URL(baseUrl).pathname.replace(/\/+$/, "")
      } catch {
        manifestBasePath = ""
      }
      await syncManifestWithQuartzIndex(manifest)
      if (cfg.mathCss && !document.querySelector(`link[href="${cfg.mathCss}"]`)) {
        const mathLink = document.createElement("link")
        mathLink.rel = "stylesheet"
        mathLink.href = cfg.mathCss
        document.head.append(mathLink)
      }
      if (cfg.customCss && !document.querySelector(`link[href="${cfg.customCss}"]`)) {
        const link = document.createElement("link")
        link.rel = "stylesheet"
        link.href = cfg.customCss
        document.head.append(link)
      }
      openDialog(manifest, cfg)
    } catch (error) {
      console.error("TDOC Export:", error)
      window.alert(`Не удалось открыть экспорт: ${error instanceof Error ? error.message : String(error)}`)
    } finally {
      button.disabled = false
    }
  })
  mountButton(button, cfg.toolbarSelector)

  // Quartz SPA navigation patches document.body with micromorph. The
  // MutationObserver usually sees the replacement, but an explicit nav hook
  // makes toolbar restoration deterministic after the new DOM is in place.
  const remountAfterNavigation = () => {
    requestAnimationFrame(() => mountButton(button, cfg.toolbarSelector))
  }
  document.addEventListener("nav", remountAfterNavigation)

  const observer = new MutationObserver(() => mountButton(button, cfg.toolbarSelector))
  observer.observe(document.body, { childList: true, subtree: true })
}

function mountButton(button: HTMLButtonElement, selector: string) {
  const selectors = selector.split(",").map(s => s.trim()).filter(Boolean)

  // Resolve every matching control, not just the first match: Quartz can
  // render duplicate/hidden search controls and SPA navigation can replace
  // toolbar nodes after the exporter has initialized.
  const controls = selectors.flatMap((s) => [...document.querySelectorAll(s)])
    .filter((el): el is HTMLElement => el instanceof HTMLElement && el.getClientRects().length > 0)

  // Quartz groups the search, theme and reader controls in a Flex component.
  // Find the nearest .flex-component ancestor shared by ALL selected controls;
  // using closest() on a single control would select its narrow item wrapper.
  const toolbarGroup = controls
    .flatMap((el) => {
      const ancestors: HTMLElement[] = []
      let parent = el.parentElement
      while (parent && parent !== document.body) {
        if (parent.classList.contains("flex-component")) ancestors.push(parent)
        parent = parent.parentElement
      }
      return ancestors
    })
    .find((group) => controls.every((el) => group.contains(el)))

  // Keep a defensive fallback for Quartz layouts without a toolbar group.
  // In the normal TDOC layout the common Flex group is always selected.
  const toolbarContainer = toolbarGroup ?? controls[0]?.closest<HTMLElement>("header") ?? document.querySelector<HTMLElement>("header")

  // Do not silently drop the button if a future Quartz layout changes.
  if (!toolbarContainer) {
    console.warn("TDOC Export: no toolbar/header found; export button was not mounted.")
    return
  }

  toolbarContainer.id = "tdoc-export-toolbar"

  let row = document.getElementById("tdoc-export-row")
  if (!row) {
    row = document.createElement("div")
    row.id = "tdoc-export-row"
    row.className = "tdoc-export-row"
    toolbarContainer.append(row)
  } else if (row.parentElement !== toolbarContainer) {
    toolbarContainer.append(row)
  }

  if (button.parentElement !== row) row.append(button)
}
function injectStyles() {
  if (document.getElementById("tdoc-export-styles")) return
  const style = document.createElement("style")
  style.id = "tdoc-export-styles"
  style.textContent = `
    #tdoc-export-toolbar{display:flex !important;flex-direction:row !important;flex-wrap:wrap !important;
      align-items:center;align-content:flex-start;box-sizing:border-box;width:100% !important;max-width:100% !important;min-width:0}
    #tdoc-export-toolbar > #tdoc-export-row{display:flex !important;position:relative;
      box-sizing:border-box;width:100% !important;max-width:100% !important;min-width:100% !important;
      flex:0 0 100% !important;align-self:stretch;order:999;margin:.5rem 0 0}
    .tdoc-export-trigger{display:flex !important;flex-direction:row !important;box-sizing:border-box;
      width:100% !important;height:40px !important;min-height:40px;max-height:40px;
      min-width:0;flex:1 1 100%;align-items:center;justify-content:center;gap:.4rem;
      white-space:nowrap;border:1px solid var(--lightgray);
      border-radius:8px;padding:.4rem .6rem;background:var(--light);color:var(--dark);
      cursor:pointer;font:inherit;font-size:.9rem}
    .tdoc-export-trigger:hover{background:var(--highlight);border-color:var(--secondary)}
    .tdoc-export-trigger img{width:18px;height:18px;object-fit:contain}
    .tdoc-export-backdrop{position:fixed;inset:0;z-index:10000;background:#0008;display:grid;
      place-items:center;padding:1rem}
    .tdoc-export-dialog{box-sizing:border-box;width:min(780px,96vw);max-height:90vh;overflow:auto;
      background:var(--light);color:var(--dark);border:1px solid var(--lightgray);
      border-radius:14px;padding:1.2rem;box-shadow:0 18px 60px #0004;font:inherit}
    .tdoc-export-dialog h2{margin:.1rem 0 1rem;font-size:1.25rem}
    .tdoc-export-toolbar{display:flex;gap:.5rem;flex-wrap:wrap;margin:.7rem 0}
    .tdoc-export-dialog button,.tdoc-export-dialog select{font:inherit}
    .tdoc-export-action{border:1px solid var(--lightgray);background:var(--light);color:var(--dark);
      border-radius:8px;padding:.5rem .8rem;cursor:pointer}
    .tdoc-export-primary{background:var(--secondary);color:white;border-color:var(--secondary)}
    .tdoc-export-action:disabled{opacity:.55;cursor:wait}
    .tdoc-export-tree{border:1px solid var(--lightgray);border-radius:8px;padding:.55rem;
      max-height:43vh;overflow:auto}
    .tdoc-export-order{margin-top:.8rem;padding:.7rem;border:1px solid var(--lightgray);border-radius:8px}
    .tdoc-export-order-list{margin:.5rem 0;padding-left:1.6rem}
    .tdoc-export-order-list li{display:flex;align-items:center;gap:.45rem;padding:.2rem 0}
    .tdoc-export-order-list li span{flex:1;min-width:0;overflow-wrap:anywhere}
    .tdoc-export-order-list button{border:1px solid #33856E;border-radius:4px;background:#33856E;color:white;padding:.1rem .5rem;cursor:pointer}
    .tdoc-export-order-list button:disabled{opacity:.35;cursor:default}
    .tdoc-export-tree-row{display:flex;align-items:center;gap:.45rem;min-height:30px;padding:2px 5px;
      border-radius:5px;color:var(--dark)}
    .tdoc-export-tree-row:hover{background:var(--highlight)}
    /* Explorer labels mirror quartz-community/explorer: folder rows use the
       header font and secondary color; document rows use the body font. */
    .tdoc-export-folder .tdoc-export-tree-row{color:var(--secondary);font-family:var(--headerFont);font-size:.95rem;font-weight:600}
    .tdoc-export-folder-label{font:inherit;color:inherit;line-height:1.5rem}
    .tdoc-export-folder .tdoc-export-tree-row:hover{color:var(--tertiary)}
    .tdoc-export-file-label{font-family:var(--bodyFont);font-weight:400;color:var(--dark);opacity:.75;line-height:1.5rem}
    .tdoc-export-file-label:hover{opacity:1;color:var(--tertiary)}
    .tdoc-export-folder-icon{margin-right:5px;color:var(--secondary);font-size:.95rem}
    .tdoc-export-tree-row input[type=checkbox]{flex:0 0 16px;order:-1}
    .tdoc-export-tree-row label{display:flex;align-items:center;gap:.45rem;min-width:0;cursor:pointer}
    .tdoc-export-disclosure{width:18px;height:22px;flex:0 0 18px;border:0;background:transparent;
      color:var(--secondary);padding:0;font-size:1.05rem;cursor:pointer}
    .tdoc-export-disclosure[aria-expanded=false]{font-size:1.25rem}
    .tdoc-export-folder-icon{color:var(--secondary);font-size:.95rem}
    .tdoc-export-file-icon{color:var(--gray);font-size:.9rem}
    .tdoc-export-children{padding-left:1.35rem;border-left:1px solid var(--lightgray);margin-left:13px}
    .tdoc-export-file-spacer{width:18px;flex:0 0 18px}
    .tdoc-export-tree input[type=checkbox]{accent-color:#33856E}
    .tdoc-export-muted{opacity:.72;font-size:.86rem}
    .tdoc-export-footer{display:flex;justify-content:space-between;gap:.8rem;align-items:center;
      flex-wrap:wrap;margin-top:1rem}
    .tdoc-export-close{float:right;display:grid;place-items:center;width:40px;height:40px;
      border:0;background:transparent;color:var(--dark);font-size:2.2rem;line-height:1;
      font-weight:400;cursor:pointer}
    .tdoc-export-status{min-height:1.3em;margin-top:.6rem;color:#33856E;font-size:.9rem}
    /* Consistent accent color for plugin actions and selection states. */
    .tdoc-export-dialog{--tdoc-export-accent:#33856E}
    .tdoc-export-dialog .tdoc-export-action{
      border-color:#33856E;background:#33856E;color:#fff
    }
    .tdoc-export-dialog .tdoc-export-action:hover:not(:disabled){
      border-color:#286b59;background:#286b59
    }
    .tdoc-export-dialog .tdoc-export-primary{
      border-color:#33856E;background:#33856E;color:#fff
    }
    /* Native form controls use the same TDOC accent as the action buttons. */
    .tdoc-export-dialog select{
      border:1px solid #33856E;border-radius:4px;accent-color:#33856E
    }
    .tdoc-export-dialog select option:checked{
      background:#33856E;color:#fff
    }
    .tdoc-export-dialog input[type="checkbox"]{
      appearance:none;-webkit-appearance:none;accent-color:#33856E;
      width:16px;height:16px;min-width:16px;margin:0 5px 0 0;
      border:1.5px solid #33856E;border-radius:3px;background:transparent;
      display:inline-grid;place-content:center;vertical-align:middle;cursor:pointer
    }
    .tdoc-export-dialog input[type="checkbox"]:checked{
      background:#33856E;border-color:#33856E
    }
    .tdoc-export-dialog input[type="checkbox"]{
      position:relative;box-sizing:border-box;flex:0 0 16px;margin:0;
      vertical-align:middle
    }
    .tdoc-export-dialog input[type="checkbox"]:checked::after{
      content:"";position:absolute;left:50%;top:50%;width:7px;height:4px;
      border:solid #fff;border-width:0 0 2px 2px;
      transform:translate(-50%,-60%) rotate(-45deg);margin:0
    }
    .tdoc-export-dialog .tdoc-export-node{
      display:flex;align-items:center;gap:.5rem
    }
    .tdoc-export-dialog .tdoc-export-node input[type="checkbox"]{
      align-self:center;justify-self:center
    }
    .tdoc-export-dialog input[type="checkbox"]:focus-visible,
    .tdoc-export-dialog select:focus-visible,
    .tdoc-export-dialog button:focus-visible{
      outline:2px solid #33856E;outline-offset:2px
    }
    .tdoc-export-dialog .tdoc-export-node:has(input[type="checkbox"]:checked){
      background:color-mix(in srgb,#33856E 12%,transparent);border-radius:5px
    }
    @media(max-width:800px){
      .tdoc-export-dialog{padding:.9rem}
      /* Keep search, theme, reader mode and export together in one compact toolbar row. */
      #tdoc-export-toolbar{--tdoc-export-accent:#33856E;display:flex !important;
        flex-direction:row !important;flex-wrap:nowrap !important;align-items:center;width:100% !important;
        min-width:0 !important;gap:.35rem}
      #tdoc-export-toolbar .search{flex:1 1 auto !important;width:auto !important;min-width:0 !important}
      #tdoc-export-toolbar .darkmode,
      #tdoc-export-toolbar .readermode{flex:0 0 auto !important}
      #tdoc-export-toolbar > #tdoc-export-row{
        display:flex !important;flex:0 0 36px !important;width:36px !important;max-width:36px !important;
        min-width:36px !important;height:36px !important;margin:0 !important;padding:0;order:999;
        align-items:center;justify-content:center;transform:none
      }
      #tdoc-export-button{display:flex !important;flex-direction:row !important;width:36px !important;
        height:36px !important;min-width:36px !important;max-width:36px !important;min-height:36px !important;
        padding:0 !important;gap:0 !important;flex:0 0 36px !important;align-items:center;justify-content:center;
        border:0 !important;border-radius:6px !important;outline:0;box-shadow:none;background:transparent !important}
      #tdoc-export-button span{display:none !important}
      #tdoc-export-button img{display:block;width:20px;height:20px;object-fit:contain}
    }
  `
  document.head.append(style)
}

function openDialog(manifest: Manifest, cfg: NonNullable<typeof config>) {
  const backdrop = document.createElement("div")
  backdrop.className = "tdoc-export-backdrop"
  const dialog = document.createElement("section")
  dialog.className = "tdoc-export-dialog"
  dialog.setAttribute("role", "dialog")
  dialog.setAttribute("aria-modal", "true")
  dialog.setAttribute("aria-label", "Экспорт документов")
  const enableDocx = cfg.enableDocxExport !== false
  const enablePdf = cfg.enablePdfExport !== false
  const formatControl = enableDocx && enablePdf
    ? '<label>Формат: <select id="tdoc-export-format"><option value="docx">Word (.docx)</option><option value="pdf">PDF (.pdf)</option></select></label>'
    : enablePdf
      ? '<label>Формат: PDF (.pdf)</label>'
      : '<label>Формат: Word (.docx)</label>'
  dialog.innerHTML = `
    <button class="tdoc-export-close" type="button" aria-label="Закрыть">×</button>
    <h2>Экспорт документов</h2>
    <p class="tdoc-export-muted">Выберите папки или отдельные документы, затем формат файла.</p>
    <div class="tdoc-export-toolbar">
      <button class="tdoc-export-action" type="button" data-action="all">Выбрать всё</button>
      <button class="tdoc-export-action" type="button" data-action="none">Снять выбор</button>
      <button class="tdoc-export-action" type="button" data-action="explorer">Выбрать видимые в проводнике</button>
    </div>
    <div class="tdoc-export-tree"></div>
    <section class="tdoc-export-order" aria-label="Порядок документов" hidden><strong>Порядок документов в файле</strong><ol class="tdoc-export-order-list"></ol><p class="tdoc-export-muted">Измените порядок стрелками; он будет использован при экспорте.</p></section>
    <div class="tdoc-export-footer">
      ${formatControl}
      <label><input id="tdoc-export-images" type="checkbox" checked> Изображения</label>
      <label><input id="tdoc-export-toc" type="checkbox" checked> Содержание</label>
      <button class="tdoc-export-action tdoc-export-primary" type="button" data-action="export">Экспортировать</button>
    </div>
    <div class="tdoc-export-status" aria-live="polite"></div>
  `
  backdrop.append(dialog)
  document.body.append(backdrop)
  const tree = dialog.querySelector<HTMLElement>(".tdoc-export-tree")!
  renderTree(tree, manifest.documents)
  const orderPanel = dialog.querySelector<HTMLElement>(".tdoc-export-order")!
  const orderList = dialog.querySelector<HTMLOListElement>(".tdoc-export-order-list")!
  let orderedSlugs: string[] = []
  const selectedInTreeOrder = () => getSelectedInTreeOrder(tree, manifest.documents)
  const refreshOrderList = (reset = false) => {
    const treeOrder = selectedInTreeOrder()
    const selectedSet = new Set(treeOrder.map(doc => doc.slug))
    if (reset || !orderedSlugs.length) orderedSlugs = treeOrder.map(doc => doc.slug)
    else {
      const previous = orderedSlugs.filter(slug => selectedSet.has(slug))
      orderedSlugs = previous.concat(treeOrder.map(doc => doc.slug).filter(slug => !previous.includes(slug)))
    }
    orderPanel.hidden = treeOrder.length < 2
    orderList.innerHTML = orderedSlugs.map((slug, index) => {
      const doc = manifest.documents.find(item => item.slug === slug)!
      return '<li data-slug="' + escapeAttr(slug) + '"><span>' + escapeHtml(doc.displayName ?? doc.title) +
        '</span><button type="button" data-move="up" aria-label="Переместить выше" ' + (index === 0 ? 'disabled' : '') + '>↑</button>' +
        '<button type="button" data-move="down" aria-label="Переместить ниже" ' + (index === orderedSlugs.length - 1 ? 'disabled' : '') + '>↓</button></li>'
    }).join("")
  }
  refreshOrderList(true)
  tree.addEventListener("change", () => refreshOrderList())
  orderPanel.addEventListener("click", event => {
    const button = (event.target as HTMLElement).closest<HTMLButtonElement>("button[data-move]")
    if (!button) return
    const item = button.closest<HTMLElement>("li[data-slug]")
    if (!item) return
    const index = orderedSlugs.indexOf(item.dataset.slug!)
    const next = index + (button.dataset.move === "up" ? -1 : 1)
    if (index < 0 || next < 0 || next >= orderedSlugs.length) return
    ;[orderedSlugs[index], orderedSlugs[next]] = [orderedSlugs[next], orderedSlugs[index]]
    refreshOrderList()
  })
  const close = () => backdrop.remove()
  dialog.querySelector(".tdoc-export-close")!.addEventListener("click", close)
  backdrop.addEventListener("click", (event) => { if (event.target === backdrop) close() })
  document.addEventListener("keydown", function escape(event) {
    if (event.key === "Escape") { close(); document.removeEventListener("keydown", escape) }
  })
  dialog.addEventListener("click", async (event) => {
    const button = (event.target as HTMLElement).closest<HTMLButtonElement>("button[data-action]")
    if (!button) return
    const action = button.dataset.action
    if (action === "all" || action === "none") {
      tree.querySelectorAll<HTMLInputElement>("input[type=checkbox]").forEach((box) => {
        box.checked = action === "all"
        box.indeterminate = false
      })
      return
    }
    if (action === "explorer") {
      selectExplorerEntries(tree, manifest.documents, cfg.explorerSelector)
      return
    }
    if (action !== "export") return
    const selected = orderedSlugs.map(slug => manifest.documents.find(doc => doc.slug === slug)).filter((doc): doc is Doc => Boolean(doc))
    if (!selected.length) { setStatus("Выберите хотя бы один документ."); return }
    button.disabled = true
    setStatus("Подготовка файлов…")
    let previewWindow: Window | null = null
    try {
      const options = {
        images: dialog.querySelector<HTMLInputElement>("#tdoc-export-images")!.checked,
        toc: dialog.querySelector<HTMLInputElement>("#tdoc-export-toc")!.checked,
        headerImageUrl: cfg.headerImagePath,
      }
      const format = dialog.querySelector<HTMLSelectElement>("#tdoc-export-format")?.value ?? (enablePdf && !enableDocx ? "pdf" : "docx")
      // Reserve a tab during the click gesture; browsers block popups after awaits.
      if (format === "pdf") {
        previewWindow = window.open("", "_blank")
        if (!previewWindow) throw new Error("Браузер заблокировал окно предпросмотра. Разрешите всплывающие окна для TDOC.")
        renderPdfProgress(previewWindow, "Загружаем шаблон оформления и подготавливаем экспорт…")
      }
      const theme = await loadTheme(cfg.themeXml)
      const linkContext = createLinkContext(selected, manifest.documents)
      if (format === "docx") {
        await exportDocx(selected, options, theme, linkContext)
        setStatus("DOCX сформирован.")
      } else {
        await exportPdf(selected, options, theme, linkContext, previewWindow!)
        setStatus("PDF сформирован и открыт в окне предпросмотра.")
      }
    } catch (error) {
      previewWindow?.close();
      console.error(error)
      setStatus(`Ошибка экспорта: ${error instanceof Error ? error.message : String(error)}`)
    } finally {
      button.disabled = false
    }
  })
  function setStatus(message: string) {
    dialog.querySelector<HTMLElement>(".tdoc-export-status")!.textContent = message
  }
}

/**
 * Refresh the export tree from Quartz's own content index every time the
 * dialog opens. This deliberately does not inspect a particular Explorer
 * component or its DOM: the content index is emitted by Quartz regardless
 * of whether the portal uses the stock Explorer or a third-party one.
 */
async function syncManifestWithQuartzIndex(manifest: Manifest): Promise<void> {
  const siteJsonUrl = (name: string) => new URL(
    (manifestBasePath || "") + "/static/" + name,
    window.location.origin,
  ).toString()

  try {
    const response = await fetch(siteJsonUrl("contentIndex.json"), { cache: "no-store" })
    if (!response.ok) throw new Error("contentIndex.json HTTP " + response.status)
    const raw = await response.json() as Record<string, any>
    const entries = (raw.content && typeof raw.content === "object" ? raw.content : raw) as Record<string, any>
    const bySlug = new Map<string, any>()

    for (const [key, entry] of Object.entries(entries)) {
      if (!entry || typeof entry !== "object") continue
      const slug = String(entry.slug || key).replace(/^\/+|\/+$/g, "")
      if (slug) bySlug.set(slug.normalize("NFC").toLocaleLowerCase(), entry)
    }

    // custom-explorer obtains folder ordering from its dedicated emitter,
    // not from contentIndex.json. Read the same public map when it exists.
    let generatedFolderOrder: Record<string, number> = {}
    try {
      const orderResponse = await fetch(siteJsonUrl("folder-order.json"), { cache: "no-store" })
      if (orderResponse.ok) {
        const orderData = await orderResponse.json() as Record<string, unknown>
        for (const [key, value] of Object.entries(orderData)) {
          const normalized = key.split("\\").join("/").replace(/^\/+|\/+$/g, "")
            .replace(/\/index$/i, "").normalize("NFC").toLocaleLowerCase()
          if (normalized && typeof value === "number" && Number.isFinite(value)) {
            generatedFolderOrder[normalized] = value
          }
        }
      }
    } catch (error) {
      console.warn("TDOC Export: folder-order.json недоступен; используется порядок из manifest.", error)
    }

    const synced: Doc[] = []
    for (const doc of manifest.documents) {
      const normalizedSlug = doc.slug.normalize("NFC").toLocaleLowerCase()
      const entry = bySlug.get(normalizedSlug)
      // Match custom-explorer visibility: published pages are in contentIndex;
      // draft index.md remains folder metadata even when removed from that index.
      if (!entry) {
        if (doc.isIndex) synced.push({ ...doc })
        continue
      }

      const frontmatter = entry.frontmatter && typeof entry.frontmatter === "object"
        ? entry.frontmatter
        : {}
      const sourcePath = String(entry.filePath || entry.relativePath || "").split("\\").join("/")
      const segments = sourcePath.split("/").filter(Boolean)
      const contentAt = segments.lastIndexOf("content")
      const sourceSegments = contentAt >= 0 ? segments.slice(contentAt + 1) : segments
      const sourceFolders = sourceSegments.slice(0, -1)
      const isIndex = doc.isIndex ?? doc.slug.split("/").at(-1)?.toLowerCase() === "index"
      const title = String(entry.title || doc.title)
      const folderKey = doc.slug.replace(/\/index$/i, "").normalize("NFC").toLocaleLowerCase()
      const folderOrder = isIndex && typeof generatedFolderOrder[folderKey] === "number"
        ? generatedFolderOrder[folderKey]
        : (typeof frontmatter.folderOrder === "number" ? frontmatter.folderOrder : doc.folderOrder)

      synced.push({
        ...doc,
        title,
        displayName: title.toLocaleLowerCase() === "index"
          ? (isIndex ? (sourceFolders.at(-1) || doc.displayName || title) : (sourceSegments.at(-1)?.replace(/\\.md$/i, "") || doc.displayName || title))
          : title,
        folderNames: sourceFolders.length ? sourceFolders : doc.folderNames,
        noteOrder: typeof frontmatter.noteOrder === "number" ? frontmatter.noteOrder : doc.noteOrder,
        folderOrder,
      })
    }

    // The custom explorer always renders notes first, then folders; the tree
    // renderer applies the same independent noteOrder/folderOrder sorting.
    manifest.documents = synced
  } catch (error) {
    console.warn("TDOC Export: не удалось синхронизировать дерево с Quartz contentIndex.json; используется manifest.", error)
  }
}

function renderTree(root: HTMLElement, docs: Doc[]) {
  type TreeNode = {
    name: string
    displayName: string
    path: string
    folders: Map<string, TreeNode>
    docs: Doc[]
    indexDoc?: Doc
    folderOrder?: number
  }
  const rootNode: TreeNode = { name: "", displayName: "", path: "", folders: new Map(), docs: [] }
  const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: "base" })

  for (const doc of docs) {
    const parts = doc.slug.split("/").filter(Boolean)
    const isIndex = doc.isIndex ?? parts.at(-1)?.toLowerCase() === "index"
    const folderParts = parts.slice(0, -1)
    let node = rootNode
    for (let index = 0; index < folderParts.length; index++) {
      const part = folderParts[index]
      const nextPath = node.path ? node.path + "/" + part : part
      if (!node.folders.has(part)) {
        const sourceName = doc.folderNames?.[index] || part
        node.folders.set(part, { name: sourceName, displayName: sourceName, path: nextPath, folders: new Map(), docs: [] })
      }
      node = node.folders.get(part)!
    }
    if (isIndex) {
      if (node !== rootNode) {
        node.indexDoc = doc
        node.folderOrder = doc.folderOrder
        if (doc.title !== "index") node.displayName = doc.title
      }
    } else {
      node.docs.push(doc)
    }
  }

  const compare = (
    a: { isFolder: boolean; name: string; order?: number },
    b: { isFolder: boolean; name: string; order?: number },
  ) => {
    if (a.isFolder !== b.isFolder) return a.isFolder ? 1 : -1
    const aHasOrder = typeof a.order === "number" && Number.isFinite(a.order)
    const bHasOrder = typeof b.order === "number" && Number.isFinite(b.order)
    if (aHasOrder && !bHasOrder) return -1
    if (!aHasOrder && bHasOrder) return 1
    if (aHasOrder && bHasOrder && a.order !== b.order) return a.order! - b.order!
    return collator.compare(a.name, b.name)
  }

  const renderNode = (node: TreeNode): string => {
    type ChildEntry =
      | { isFolder: false; name: string; order?: number; doc: Doc }
      | { isFolder: true; name: string; order?: number; folder: TreeNode }
    const children: ChildEntry[] = [
      ...[...node.docs].map(doc => ({ isFolder: false as const, name: doc.displayName ?? doc.title, order: doc.noteOrder, doc })),
      ...[...node.folders.values()].map(folder => ({ isFolder: true as const, name: folder.displayName, order: folder.folderOrder, folder })),
    ].sort(compare)

    return children.map(child => {
      if (!child.isFolder) {
        const doc = child.doc
        const id = idFor(doc.slug)
        return '<div class="tdoc-export-tree-row tdoc-export-file-row"><input type="checkbox" data-slug="' +
          escapeAttr(doc.slug) + '" id="' + id + '"><label for="' + id +
          '" class="tdoc-export-file-label">' + escapeHtml(doc.displayName ?? doc.title) + '</label></div>'
      }

      const folder = child.folder
      const id = idFor("folder:" + folder.path)
      const indexSlug = folder.indexDoc && !folder.indexDoc.isDraft ? folder.indexDoc.slug : ""
      return '<div class="tdoc-export-folder" data-folder-node="' + escapeAttr(folder.path) +
        '"><div class="tdoc-export-tree-row"><input type="checkbox" data-folder="' +
        escapeAttr(folder.path) + '" ' + (indexSlug ? 'data-index-slug="' + escapeAttr(indexSlug) + '"' : "") +
        ' id="' + id + '"><button class="tdoc-export-disclosure" type="button" aria-label="Развернуть папку" aria-expanded="false">›</button>' +
        '<label for="' + id + '" class="tdoc-export-folder-label">' + escapeHtml(folder.displayName) +
        '</label></div><div class="tdoc-export-children" hidden>' + renderNode(folder) + '</div></div>'    }).join("")
  }

  root.innerHTML = renderNode(rootNode)
  root.querySelectorAll<HTMLButtonElement>(".tdoc-export-disclosure").forEach(button => {
    button.addEventListener("click", () => {
      const folder = button.closest<HTMLElement>(".tdoc-export-folder")!
      const children = folder.querySelector<HTMLElement>(":scope > .tdoc-export-children")!
      const expanded = button.getAttribute("aria-expanded") === "true"
      button.setAttribute("aria-expanded", String(!expanded))
      button.setAttribute("aria-label", expanded ? "Развернуть папку" : "Свернуть папку")
      button.textContent = expanded ? "›" : "⌄"
      children.hidden = expanded
    })
  })
  root.querySelectorAll<HTMLInputElement>("input[data-folder]").forEach(box => {
    box.addEventListener("change", () => {
      const folder = box.closest<HTMLElement>(".tdoc-export-folder")!
      folder.querySelectorAll<HTMLInputElement>("input[data-slug],input[data-folder]").forEach(child => {
        child.checked = box.checked
        child.indeterminate = false
      })
      updateFolderStates(root)
    })
  })
  root.querySelectorAll<HTMLInputElement>("input[data-slug]").forEach(box => {
    box.addEventListener("change", () => updateFolderStates(root))
  })
}

function getSelectedInTreeOrder(root: HTMLElement, docs: Doc[]): Doc[] {
  const bySlug = new Map(docs.map(doc => [doc.slug, doc]))
  const result: Doc[] = []
  const visit = (container: Element) => {
    for (const child of [...container.children]) {
      if (child.classList.contains("tdoc-export-file-row")) {
        const box = child.querySelector<HTMLInputElement>("input[data-slug]")
        if (box?.checked) {
          const doc = bySlug.get(box.dataset.slug!)
          if (doc) result.push(doc)
        }
      } else if (child.classList.contains("tdoc-export-folder")) {
        const folderBox = child.querySelector<HTMLInputElement>(":scope > .tdoc-export-tree-row input[data-folder]")
        if (folderBox?.checked && folderBox.dataset.indexSlug) {
          const indexDoc = bySlug.get(folderBox.dataset.indexSlug)
          if (indexDoc) result.push(indexDoc)
        }
        const nested = child.querySelector<HTMLElement>(":scope > .tdoc-export-children")
        if (nested) visit(nested)
      }
    }
  }
  visit(root)
  return result
}

function updateFolderStates(root: Element) {
  const folders=[...root.querySelectorAll<HTMLElement>(".tdoc-export-folder")].reverse()
  for(const folder of folders){ const children=folder.querySelector<HTMLElement>(":scope > .tdoc-export-children"); const boxes=children?[...children.querySelectorAll<HTMLInputElement>(":scope > .tdoc-export-tree-row input[data-slug],:scope > .tdoc-export-folder > .tdoc-export-tree-row input[data-folder]")]:[]; const parent=folder.querySelector<HTMLInputElement>(":scope > .tdoc-export-tree-row input[data-folder]"); if(!parent) continue; const ownIndex=Boolean(parent.dataset.indexSlug && parent.checked); parent.checked=boxes.length===0 ? ownIndex : boxes.every(box=>box.checked)&&(!parent.dataset.indexSlug||ownIndex); parent.indeterminate=boxes.some(box=>box.checked||box.indeterminate)&&!parent.checked }
}
function selectExplorerEntries(tree: HTMLElement, docs: Doc[], selector: string) {
  const explorer = document.querySelector(selector)
  if (!explorer) return
  const hrefs = new Set([...explorer.querySelectorAll<HTMLAnchorElement>(".explorer-content a[href], a[href]")]
    .filter((anchor) => anchor.getClientRects().length > 0)
    .map((anchor) => {
      try { return normalizePath(new URL(anchor.getAttribute("href")!, location.href).pathname) }
      catch { return "" }
    }))
  for (const box of tree.querySelectorAll<HTMLInputElement>("input[data-slug]")) {
    const doc = docs.find((item) => item.slug === box.dataset.slug)
    box.checked = Boolean(doc && hrefs.has(normalizePath(new URL(doc.url, location.origin).pathname)))
    updateFolderStates(tree)
  }
}

function normalizePath(path: string) {
  return decodeURIComponent(path).replace(/\\/g, "/").replace(/\/+$/, "") || "/"
}

async function loadTheme(url?: string): Promise<Theme> {
  const theme: Theme = {
    margins: [20, 15, 20, 30], headerDistance: 12.7,
    font: "Plumb", fontSize: "11pt", color: "#000000",
    bodyFirstLine: 11.9, bodyAfter: 6, bodyLine: 12,
    figureCaptionBefore: 10, figureCaptionAfter: 18, figureCaptionSize: "9pt",
    tableCaptionBefore: 3, tableCaptionAfter: 6, tableCaptionSize: "9pt",
    tableFontSize: "9pt", tableHeaderColor: "#FFFFFF",
    headerFontSize: "10pt", headerLabel: "Дата формирования",
    headings: new Map(), tableBorder: "#000000", tableHeader: "#808080", tablePadding: "4.5pt",
  }
  if (!url) return theme
  try {
    const response = await fetch(url)
    if (!response.ok) return theme
    const xml = new DOMParser().parseFromString(await response.text(), "application/xml")
    if (xml.querySelector("parsererror")) return theme
    const margins = xml.querySelector("margins")
    if (margins) {
      theme.margins = ["top", "right", "bottom", "left"].map((key, index) =>
        parseFloat(margins.getAttribute(key) ?? String(theme.margins[index]))) as Theme["margins"]
      theme.headerDistance = parseFloat(margins.getAttribute("header") ?? String(theme.headerDistance))
    }
    const font = xml.querySelector("document > font")
    if (font) {
      theme.font = font.getAttribute("family") ?? theme.font
      theme.fontSize = font.getAttribute("size") ?? theme.fontSize
      theme.color = font.getAttribute("color") ?? theme.color
    }
    const body = xml.querySelector("document > body")
    if (body) {
      theme.bodyFirstLine = parseFloat(body.getAttribute("first-line-indent") ?? String(theme.bodyFirstLine))
      theme.bodyAfter = parseFloat(body.getAttribute("after") ?? String(theme.bodyAfter))
      theme.bodyLine = parseFloat(body.getAttribute("line") ?? String(theme.bodyLine))
    }
    const figureCaption = xml.querySelector("document > figure-caption")
    if (figureCaption) {
      theme.figureCaptionSize = figureCaption.getAttribute("size") ?? theme.figureCaptionSize
      theme.figureCaptionBefore = parseFloat(figureCaption.getAttribute("before") ?? String(theme.figureCaptionBefore))
      theme.figureCaptionAfter = parseFloat(figureCaption.getAttribute("after") ?? String(theme.figureCaptionAfter))
    }
    const tableCaption = xml.querySelector("document > table-caption")
    if (tableCaption) {
      theme.tableCaptionSize = tableCaption.getAttribute("size") ?? theme.tableCaptionSize
      theme.tableCaptionBefore = parseFloat(tableCaption.getAttribute("before") ?? String(theme.tableCaptionBefore))
      theme.tableCaptionAfter = parseFloat(tableCaption.getAttribute("after") ?? String(theme.tableCaptionAfter))
    }
    xml.querySelectorAll("heading").forEach((node) => {
      const level = Number(node.getAttribute("level"))
      if (level) theme.headings.set(level, {
        size: node.getAttribute("size") ?? undefined,
        color: node.getAttribute("color") ?? undefined,
        before: node.getAttribute("before") ?? undefined,
        after: node.getAttribute("after") ?? undefined,
        indent: node.getAttribute("indent") ?? undefined,
      })
    })
    const headerSettings = xml.querySelector("document > header")
    if (headerSettings) {
      theme.headerFontSize = headerSettings.getAttribute("font-size") ?? theme.headerFontSize
      theme.headerLabel = headerSettings.getAttribute("date-label") ?? theme.headerLabel
    }
    const table = xml.querySelector("document > table")
    if (table) {
      theme.tableBorder = table.getAttribute("border-color") ?? theme.tableBorder
      theme.tableHeader = table.getAttribute("header-background") ?? theme.tableHeader
      theme.tableHeaderColor = table.getAttribute("header-color") ?? theme.tableHeaderColor
      theme.tablePadding = table.getAttribute("cell-padding") ?? theme.tablePadding
      theme.tableFontSize = table.getAttribute("font-size") ?? theme.tableFontSize
    }
  } catch (error) {
    console.warn("TDOC Export: не удалось прочитать XML-тему", error)
  }
  return theme
}
function createLinkContext(selected: Doc[], allDocs: Doc[]): LinkContext {
  return {
    selectedSlugs: new Set(selected.map(doc => normalizeSlug(doc.slug))),
    bySlug: new Map(allDocs.map(doc => [normalizeSlug(doc.slug), doc])),
  }
}
function normalizeSlug(value: string) {
  const decoded = safeDecodeURIComponent(value.trim())
  return decoded.split(/[?#]/, 1)[0].replace(/\\/g, "/").replace(/^\/+|\/+$/g, "")
    .replace(/\.md$/i, "").normalize("NFC").toLocaleLowerCase()
}
function safeDecodeURIComponent(value: string) {
  try { return decodeURIComponent(value) } catch { return value }

}
// Word bookmark names are restricted: start with a letter and contain only
// letters, digits or underscores. Hyphens in the previous names caused Word
// to ignore the bookmarks and resolve internal links to the document start.
function bookmarkToken(value: string) { return idFor(value).replace(/[^A-Za-z0-9]/g, "") }
function docAnchor(slug: string) { return "tdoc_" + bookmarkToken(normalizeSlug(slug)) }
function headingKey(value: string) {
  return value.trim().toLocaleLowerCase().replace(/[*_~]/g, "").replace(/[^\p{L}\p{N}\s-]/gu, "").replace(/\s+/g, "-")
}
function headingAnchor(slug: string, heading: string) { return docAnchor(slug) + "_h_" + bookmarkToken(headingKey(heading)) }
function blockAnchor(slug: string, blockId: string) { return docAnchor(slug) + "_b_" + bookmarkToken(blockId.replace(/^\^/, "")) }
function targetContainsAnchor(targetDoc: Doc, heading: string): boolean {
  let inFence = false
  const lines = targetDoc.markdown.split("\n")
  if (heading.startsWith("^")) {
    const wanted = heading.slice(1).trim()
    return lines.some(line => {
      if (/^\s{0,3}(\`{3,}|~{3,})/.test(line)) { inFence = !inFence; return false }
      if (inFence) return false
      const match = line.match(/(?:^|[ \t])\^([A-Za-z0-9_-]+)[ \t]*$/)
      return Boolean(match && match[1] === wanted)
    })
  }
  const wanted = headingKey(heading)
  return lines.some(line => {
    if (/^\s{0,3}(\`{3,}|~{3,})/.test(line)) { inFence = !inFence; return false }
    if (inFence) return false
    const match = line.match(/^\s{0,3}#{1,6}\s+(.+?)\s*#*\s*$/)
    return Boolean(match && headingKey(match[1]) === wanted)
  })
}
function resolveWikiTarget(target: string, doc: Doc, links: LinkContext) {
  const [rawPath, rawHeading] = target.split("#", 2)
  const path = rawPath.trim() || doc.slug
  const base = doc.slug.includes("/") ? doc.slug.slice(0, doc.slug.lastIndexOf("/") + 1) : ""
  const clean = (value: string) => {
    const parts: string[] = []
    for (const segment of value.replace(/\\/g, "/").split("/")) {
      if (!segment || segment === ".") continue
      if (segment === "..") { parts.pop(); continue }
      parts.push(segment)
    }
    return normalizeSlug(parts.join("/").replace(/\.md$/i, ""))
  }
  const absolutePath = rawPath.trim().startsWith("/")
  const candidates = absolutePath
    ? [clean(path)]
    : [clean(path), clean(base + path), clean(path.split("/").pop() ?? path)]
  if (path && !/\/index$/i.test(path) && !/\.md$/i.test(path)) {
    const folderCandidates = absolutePath ? [clean(path + "/index")] : [clean(path + "/index"), clean(base + path + "/index")]
    candidates.unshift(...folderCandidates)
  }
  let resolved = candidates.map(candidate => links.bySlug.get(candidate)).find(Boolean)
  if (!resolved) {
    const wanted = clean(path.split("/").pop() ?? path)
    resolved = [...links.bySlug.values()].find(item => {
      const slug = clean(item.slug)
      const title = clean(item.title)
      const basename = clean(item.slug.split("/").pop() ?? item.slug)
      return slug === wanted || title === wanted || basename === wanted ||
        slug.endsWith("/" + wanted) || title.endsWith(wanted) || basename.endsWith(wanted)
    })
  }
  const heading = rawHeading?.trim().replace(/\\+$/g, "")
  if (resolved) {
    const anchor = heading ? (heading.startsWith("^") ? blockAnchor(resolved.slug, heading) : headingAnchor(resolved.slug, heading)) : docAnchor(resolved.slug)
    const resolvedSlug = normalizeSlug(resolved.slug)
    const included = [...links.selectedSlugs].some(slug => normalizeSlug(slug) === resolvedSlug)
    const anchorExists = !heading || targetContainsAnchor(resolved, heading)
    // Internal Word links are valid only when both the document and exact
    // target are present in this export. Otherwise send the reader to Quartz.
    if (included && anchorExists) return "#" + anchor
    return new URL(resolved.url, location.origin).href + (heading ? "#" + (heading.startsWith("^") ? heading.slice(1) : headingKey(heading)) : "")
  }
  // Unresolved wiki targets still belong to this Quartz site. Resolve from its
  // configured base path rather than relative to the current article URL.
  const normalizedPath = normalizeSlug(absolutePath ? path : base + path).replace(/^\/+|\/+$/g, "")
  const basePath = manifestBasePath ? manifestBasePath.replace(/\/+$/, "") + "/" : "/"
  const sitePath = normalizedPath.split("/").filter(Boolean).map(segment => encodeURIComponent(segment)).join("/")
  const targetUrl = new URL(basePath + sitePath + (sitePath && !/\/index$/i.test(sitePath) ? "/" : ""), location.origin)
  if (heading) targetUrl.hash = heading.startsWith("^") ? heading.slice(1) : headingKey(heading)
  return targetUrl.href
}
function findEmbeddedDocument(target: string, doc: Doc, links: LinkContext): { doc: Doc; heading?: string } | undefined {
  const [rawPath, rawHeading] = target.split("#", 2)
  const path = rawPath.trim() || doc.slug
  const base = doc.slug.includes("/") ? doc.slug.slice(0, doc.slug.lastIndexOf("/") + 1) : ""
  const clean = (value: string) => normalizeSlug(value.replace(/\\/g, "/").replace(/\.md$/i, "").replace(/^\/+/, ""))
  const basename = path.split("/").pop() || path
  const candidates = [clean(path), clean(base + path), clean(basename)]
  if (path && !/\/index$/i.test(path) && !/\.md$/i.test(path)) candidates.unshift(clean(path + "/index"), clean(base + path + "/index"))
  let found = candidates.map(key => links.bySlug.get(key)).find(Boolean)
  if (!found) {
    // Obsidian links commonly use the human-readable note title with spaces,
    // while Quartz slugs use hyphens. Compare both through headingKey.
    const wanted = headingKey(basename.replace(/\.md$/i, ""))
    found = [...links.bySlug.values()].find(item =>
      headingKey(item.title) === wanted ||
      headingKey(item.slug.split("/").pop() || item.slug) === wanted ||
      clean(item.title) === clean(basename))
  }
  return found ? { doc: found, heading: rawHeading?.trim().replace(/\\+$/g, "") || undefined } : undefined
}

function embeddedSectionMarkdown(doc: Doc, heading?: string): string {
  if (!heading) return doc.markdown
  const lines = doc.markdown.split("\n")
  let inFence = false, start = -1, level = 7
  for (let i = 0; i < lines.length; i++) {
    if (/^\s{0,3}(`{3,}|~{3,})/.test(lines[i])) { inFence = !inFence; continue }
    if (inFence) continue
    const match = lines[i].match(/^\s{0,3}(#{1,6})\s+(.+?)\s*#*\s*$/)
    if (!match) continue
    if (start < 0 && headingKey(match[2]) === headingKey(heading)) { start = i; level = match[1].length; continue }
    if (start >= 0 && match[1].length <= level) return lines.slice(start, i).join("\n")
  }
  return start >= 0 ? lines.slice(start).join("\n") : ""
}
async function markdownHtml(doc: Doc, links: LinkContext, embedDepth = 0) {
  // Obsidian block IDs may be standalone lines or suffixes at the end of a
  // paragraph/list item. Ignore fenced code blocks so literal examples survive.
  let inFence = false
  const withBlockMarkers = doc.markdown.split("\n").map((line) => {
    const fence = line.match(/^\s{0,3}(`{3,}|~{3,})/)
    if (fence) { inFence = !inFence; return line }
    if (inFence) return line
    const standalone = line.match(/^\^([A-Za-z0-9_-]+)\s*$/)
    if (standalone) return `<span data-tdoc-block="${standalone[1]}"></span>`
    const suffix = line.match(/^(.*?)[ \t]+\^([A-Za-z0-9_-]+)[ \t]*$/)
    if (suffix) return `${suffix[1]}<span data-tdoc-block="${suffix[2]}"></span>`
    return line
  }).join("\n")
  // Process Obsidian embeds in one pass: image attachments remain images;
  // document embeds are expanded to their Markdown fragment.
  const embeddedHtml = new Map<string, { doc: Doc; markdown: string }>()
  let embedCounter = 0
  let source = withBlockMarkers.replace(/!\[\[([\s\S]*?)\]\]/g, (_all, payload: string) => {
    const separator = payload.match(/\\?\|/)
    const splitAt = separator?.index ?? -1
    const rawTarget = (splitAt >= 0 ? payload.slice(0, splitAt) : payload).trim().replace(/\\+$/g, "")
    const alias = splitAt >= 0 ? payload.slice(splitAt + separator![0].length).trim() : ""
    const assetPath = rawTarget.split(/[?#]/, 1)[0]
    if (/\.(?:png|jpe?g|gif|svg|webp|avif|bmp)$/i.test(assetPath)) {
      const alt = alias || assetPath.split("/").pop() || rawTarget
      return "![" + alt + "](" + resolveAssetUrl(rawTarget, doc) + ")"
    }
    const embedded = findEmbeddedDocument(rawTarget, doc, links)
    if (embedded && embedDepth < 6) {
      const fragment = embeddedSectionMarkdown(embedded.doc, embedded.heading)
      if (fragment.trim()) {
        const token = "TDOCEMBEDPLACEHOLDER" + embedCounter++ + "END"
        embeddedHtml.set(token, { doc: embedded.doc, markdown: fragment })
        return token
      }
    }
    const label = alias || rawTarget.split("#").pop()?.split("/").pop() || rawTarget
    return "[" + label + "](" + resolveWikiTarget(rawTarget, doc, links) + ")"
  })

  // Wiki links may occur inside GFM tables, where the alias separator is
  source = source.replace(/(?<!!)\[\[([^\]]+)\]\]/g, (_all, payload: string) => {
    const separator = payload.match(/\\?\|/)
    const splitAt = separator?.index ?? -1
    const rawTarget = splitAt >= 0 ? payload.slice(0, splitAt) : payload
    const rawAlias = splitAt >= 0 ? payload.slice(splitAt + separator![0].length) : ""
    const target = rawTarget.trim().replace(/\\+$/g, "")
    const alias = rawAlias.trim()
    const href = resolveWikiTarget(target, doc, links)
    const cleanTarget = target.split("#").pop()?.split("/").pop()?.trim() || target.trim()
    const label = (alias || cleanTarget).replace(/\\/g, "")
    return "[" + label + "](" + href + ")"
  })
  // Obsidian ==highlight== is unsupported in Word/PDF; retain only its text.
  source = source.replace(/==([^=\n]+)==/g, "$1")
  // Strip metadata accidentally stored as visible body text.
  source = source.replace(/^\s*(?:publish|created|modified|published|noteOrder)\s*:\s*.*(?:\r?\n|$)/gim, "")
  source = source.replace(/\[([^\]]+)\]\(([^)]+)\)/g, (_all, label: string, rawHref: string) => {
    const href = rawHref.trim()
    // Links produced by resolveWikiTarget already contain final DOCX bookmark names.
    // Do not reinterpret them as ordinary Markdown heading fragments: doing so hashes
    // the bookmark name again and leaves Word unable to find the target.
    if (/^#tdoc[_-]/i.test(href)) return _all
    if (/^#\^/.test(href)) return "[" + label + "](#" + blockAnchor(doc.slug, decodeURIComponent(href.slice(2))) + ")"
    if (/^#/.test(href)) return "[" + label + "](#" + headingAnchor(doc.slug, decodeURIComponent(href.slice(1))) + ")"
    if (/^(https?:|mailto:|tel:)/i.test(href) || /\.(?:png|jpe?g|gif|svg|webp|pdf|zip)(?:[?#]|$)/i.test(href)) return _all
    if (/\.md(?:#|$)/i.test(href) || (!/^[a-z][a-z0-9+.-]*:/i.test(href) && !href.startsWith("/") && !/^(?:#|\?|\/)/.test(href))) {
      const [path, fragment] = href.split("#", 2)
      // Resolve path and fragment together; appending a fragment to an already
      // anchored document URL creates an invalid link with two # fragments.
      const target = path + (fragment ? "#" + safeDecodeURIComponent(fragment) : "")
      const resolved = resolveWikiTarget(target, doc, links)
      return "[" + label + "](" + resolved + ")"
    }
    return _all
  })
  const math: Array<{ latex: string; display: boolean }> = []
  source = source.replace(/\$\$([\s\S]+?)\$\$|\\\[([\s\S]+?)\\\]|\\\(([\s\S]+?)\\\)|(?<!\$)\$([^\n$]+?)\$(?!\$)/g,
    (_all, blockDollar: string, blockBracket: string, inlineParen: string, inlineDollar: string) => {
      const display = blockDollar !== undefined || blockBracket !== undefined
      const latex = blockDollar ?? blockBracket ?? inlineParen ?? inlineDollar ?? ""
      const token = "TDOCMATHPLACEHOLDER" + math.length + "END"
      math.push({ latex, display })
      return display ? "\n\n" + token + "\n\n" : token
    })
  let html = await marked.parse(source, { gfm: true, breaks: false })
  for (const [token, fragment] of embeddedHtml) {
    const fragmentDoc = { ...fragment.doc, markdown: fragment.markdown }
    const fragmentHtml = await markdownHtml(fragmentDoc, links, embedDepth + 1)
    html = html.replace("<p>" + token + "</p>", fragmentHtml).replaceAll(token, fragmentHtml)
  }
  const parsed = new DOMParser().parseFromString(html, "text/html")
  // Final sanitation: block references are navigation metadata, never visible prose.
  const textWalker = parsed.createTreeWalker(parsed.body, NodeFilter.SHOW_TEXT)
  const textNodes: Text[] = []
  while (textWalker.nextNode()) textNodes.push(textWalker.currentNode as Text)
  for (const textNode of textNodes) {
    const parent = textNode.parentElement
    if (parent?.closest("code,pre,script,style")) continue
    textNode.textContent = (textNode.textContent ?? "")
      .replace(/[ \\t]+\\^[A-Za-z0-9_-]+(?=\\s*$)/g, "")
      // Colored circles are editorial markers in the Markdown source, not document content.
      .replace(/[🔴🟠🟡🟢🔵🟣⚫⚪🟤]/gu, "")
  }
  const headingOccurrences = new Map<string, number>()
  parsed.querySelectorAll<HTMLElement>("h1,h2,h3,h4,h5,h6").forEach(heading => {
    const baseAnchor = headingAnchor(doc.slug, heading.textContent ?? "")
    const occurrence = (headingOccurrences.get(baseAnchor) ?? 0) + 1
    headingOccurrences.set(baseAnchor, occurrence)
    heading.id = occurrence === 1 ? baseAnchor : baseAnchor + "-" + occurrence
  })
  parsed.querySelectorAll(".article-meta,.content-meta,.page-meta,.metadata,.publish-date,.modified-date,[data-page-metadata]").forEach(node => node.remove())
  parsed.querySelectorAll("p,li,td,th").forEach(node => {
    const text = node.textContent?.trim() ?? ""
    if (/^(publish|created|modified|published|noteOrder)\s*:/i.test(text)) node.remove()
  })
  // Keep figure images and captions inside their original borderless Markdown tables.
  parsed.body.querySelector("h1")?.setAttribute("data-tdoc-doc-anchor", docAnchor(doc.slug))
  parsed.querySelectorAll<HTMLElement>("span[data-tdoc-block]").forEach(marker => {
    const blockId = marker.dataset.tdocBlock ?? ""
    const parent = marker.parentElement
    const markerOnlyParagraph = parent?.tagName === "P" &&
      ![...parent.childNodes].some(child => child !== marker && (child.textContent ?? "").trim())
    const target = markerOnlyParagraph
      ? (parent?.previousElementSibling as HTMLElement | null) ?? parent
      : parent
    if (target && blockId) target.id = blockAnchor(doc.slug, blockId)
    marker.remove()
  })
  html = parsed.body.innerHTML
  math.forEach((item, index) => {
    const rendered = katex.renderToString(item.latex, { displayMode: item.display, throwOnError: false, strict: "ignore" })
    html = html.replaceAll("TDOCMATHPLACEHOLDER" + index + "END", rendered)
  })
  return html
}

function siteAssetPath(path: string, doc: Doc): string {
  const page = new URL(doc.url, location.origin)
  const baseSegments = page.pathname.split("/").filter(Boolean)
  const basePrefix = manifestBasePath || (baseSegments.length > 1 ? "/" + baseSegments[0] : "")
  const normalized = path.replace(/^\/+/, "")
  return new URL((basePrefix || "") + "/" + normalized, location.origin).href
}

function resolveAssetUrl(source: string, doc: Doc): string {
  const cleaned = source.trim().replace(/^<|>$/g, "").replace(/\\/g, "/")
  if (/^(https?:|data:|blob:)/i.test(cleaned)) return cleaned
  const pageUrl = new URL(doc.url, location.origin)
  const pathOnly = cleaned.split(/[?#]/, 1)[0].replace(/^\/+/, "")
  const normalized = pathOnly.replace(/^content\//i, "")
  if (/^(media|Media|files|static)\//i.test(normalized)) return siteAssetPath(normalized, doc)
  return new URL(cleaned, pageUrl).href
}
/**
 * Resolve the exact path authored in Markdown first. For Obsidian attachments,
 * also try that same relative path under content/media; never fall back to a
 * basename because two folders may contain different files with the same name.
 */
function resolveAssetCandidates(source: string, doc: Doc): string[] {
  const cleaned = source.trim().replace(/^<|>$/g, "").replace(/\\/g, "/")
  if (/^(data:|blob:)/i.test(cleaned)) return [cleaned]

  const pageUrl = new URL(doc.url, location.origin)
  const candidates: string[] = []
  const add = (value: string) => {
    try {
      const url = new URL(value, location.origin)
      if (url.origin === location.origin) candidates.push(url.href)
    } catch {}
  }

  let pathValue = cleaned
  if (/^https?:/i.test(cleaned)) {
    const parsed = new URL(cleaned)
    if (parsed.origin !== location.origin) return [cleaned]
    try { pathValue = decodeURIComponent(parsed.pathname) } catch { pathValue = parsed.pathname }
    const baseSegments = pageUrl.pathname.split("/").filter(Boolean)
    const basePrefix = baseSegments.length > 1 ? "/" + baseSegments[0] : ""
    if (basePrefix && pathValue.startsWith(basePrefix + "/")) {
      pathValue = pathValue.slice(basePrefix.length + 1)
    } else {
      pathValue = pathValue.replace(/^\/+/, "")
    }
  }

  const pathOnly = pathValue.split(/[?#]/, 1)[0].replace(/^\/+/, "")
  const normalized = pathOnly.replace(/^content\//i, "")
  const variants = new Set<string>([normalized])
  if (/^media\//i.test(normalized)) variants.add(normalized.replace(/^media\//i, "Media/"))
  if (/^Media\//i.test(normalized)) variants.add(normalized.replace(/^Media\//i, "media/"))

  for (const variant of variants) {
    add(siteAssetPath(variant, doc))
    add("/" + variant)
    add(new URL(variant, pageUrl).href)
    add("/content/" + variant)
  }

  if (!/^(media|Media|files|static)\//i.test(normalized)) {
    add(new URL(pathValue, pageUrl).href)
    add(siteAssetPath("media/" + normalized, doc))
    add("/media/" + normalized)
    add("/content/media/" + normalized)
    add(siteAssetPath("Media/" + normalized, doc))
    add("/Media/" + normalized)
  }

  return [...new Set(candidates)]
}

async function exportDocx(docs: Doc[], options: ExportOptions, theme: Theme, links: LinkContext) {
  const blob = await buildDocxBlob(docs, options, theme, links)
  downloadBlob(blob, makeFilename(docs, "docx"))
}

function repairPageReferenceFieldsInBody(body: any): void {
  const fieldType = (node: any): string | undefined => {
    const content = node?.["w:fldChar"]
    if (!Array.isArray(content)) return undefined
    const attributes = content.find((part: any) => part && typeof part === "object" && part._attr)?._attr
    return attributes?.["w:fldCharType"]
  }
  const instructionText = (node: any): string => {
    const content = node?.["w:instrText"]
    return Array.isArray(content) ? content.filter((part: any) => typeof part === "string").join("") : ""
  }
  const visit = (node: any): void => {
    if (Array.isArray(node)) {
      for (const child of node) visit(child)
      return
    }
    if (!node || typeof node !== "object") return
    const runs = node["w:r"]
    if (Array.isArray(runs)) {
      const instructionIndex = runs.findIndex((child: any) => /\bPAGEREF\b/i.test(instructionText(child)))
      const hasSeparate = runs.some((child: any) => fieldType(child) === "separate")
      const endIndex = runs.findIndex((child: any) => fieldType(child) === "end")
      if (instructionIndex >= 0 && !hasSeparate && endIndex > instructionIndex) {
        runs.splice(instructionIndex + 1, 0, {
          "w:fldChar": [{ _attr: { "w:fldCharType": "separate" } }],
        })
      }
    }
    for (const value of Object.values(node)) visit(value)
  }
  visit(body)
}

async function loadHeaderImage(url?: string): Promise<Uint8Array> {
  if (!url) return Uint8Array.from(atob(CORPORATE_LOGO_PNG_BASE64), char => char.charCodeAt(0))
  const response = await fetch(url, { cache: "no-store" })
  if (!response.ok) throw new Error(`Не удалось загрузить изображение колонтитула: HTTP ${response.status} (${url})`)
  return new Uint8Array(await response.arrayBuffer())
}

async function buildDocxBlob(docs: Doc[], options: ExportOptions, theme: Theme, links: LinkContext, pdfMode = false): Promise<Blob> {
  nextBookmarkNumericId = 0
  const blocks: any[] = []
  const prepared: Array<{ doc: Doc; html: string; tocEntries: any[] }> = []

  for (const doc of docs) {
    const html = await markdownHtml(doc, links)
    const parsed = new DOMParser().parseFromString(html, "text/html")
    const headings = [...parsed.querySelectorAll<HTMLElement>("h1,h2,h3,h4,h5,h6")]
    let titleHeadingSkipped = false
    const tocHeadings = headings.filter(heading => {
      if (!titleHeadingSkipped && heading.tagName === "H1" &&
        heading.textContent?.trim().toLocaleLowerCase() === doc.title.trim().toLocaleLowerCase()) {
        titleHeadingSkipped = true
        return false
      }
      return true
    })
    parsed.querySelectorAll("table").forEach(table => { if (isFigureTable(table)) table.classList.add("tdoc-export-figure") })
    const tocEntries = [
      { title: doc.title, level: 1, page: 1, href: docAnchor(doc.slug) },
      ...tocHeadings
        .filter(heading => Number(heading.tagName.slice(1)) <= 6)
        .map(heading => ({
          title: heading.textContent?.trim() ?? "",
          level: Number(heading.tagName.slice(1)),
          page: 1,
          href: heading.id || headingAnchor(doc.slug, heading.textContent ?? ""),
        }))
        .filter(entry => entry.title),
    ]
    prepared.push({ doc, html, tocEntries })
  }

  if (options.toc) {
    blocks.push(new Paragraph({ text: "Содержание", style: "TdocContentsTitle" }))
    blocks.push(new TableOfContents("Содержание", {
      hyperlink: true,
      headingStyleRange: "1-6",
      stylesWithLevels: [new StyleLevel("TdocDocumentTitle", 1)],
      beginDirty: false,
    }))
    blocks.push(new Paragraph({ pageBreakBefore: true, text: "" }))
  }

  for (let index = 0; index < prepared.length; index++) {
    const { doc, html } = prepared[index]
    if (index > 0) blocks.push(new Paragraph({ pageBreakBefore: true, text: "" }))
    blocks.push(new Paragraph({
      style: "TdocDocumentTitle",
      children: [
        uniqueBookmark({ id: docAnchor(doc.slug), children: [new TextRun("")] }),
        uniqueBookmark({ id: headingAnchor(doc.slug, doc.title), children: [new TextRun("")] }),
        new TextRun(doc.title),
      ],
    }))
    blocks.push(...await htmlToDocxBlocks(html, doc, options.images, theme, 0, true, pdfMode))
  }

  const noBorders = Object.fromEntries(
    ["top", "bottom", "left", "right", "insideHorizontal", "insideVertical"].map(edge => [
      edge, { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
    ]),
  ) as any
  const dateText = new Date().toLocaleDateString("ru-RU")
  const logoBytes = await loadHeaderImage(options.headerImageUrl)
  const header = new Header({
    children: [new Table({
      rows: [new TableRow({ children: [
        new TableCell({
          children: [new Paragraph({
            style: "TdocHeader",
            // Match the source logo's 94:15 aspect ratio and give the header row
            // enough line height so Word/LibreOffice cannot clip the inline drawing.
            spacing: { before: 0, after: 0, line: 360, lineRule: "atLeast" },
            children: [new ImageRun({ type: "png", data: logoBytes, transformation: { width: 115, height: 18.35 } })],
          })],
          width: { size: 25, type: WidthType.PERCENTAGE },
          margins: { top: 0, bottom: 0, left: 0, right: 0 }, borders: noBorders,
        }),
        new TableCell({
          children: [new Paragraph({
            style: "TdocHeader", alignment: "center",
            text: theme.headerLabel + ": " + dateText,
          })],
          width: { size: 65, type: WidthType.PERCENTAGE },
          margins: { top: 0, bottom: 0, left: 0, right: 0 }, borders: noBorders,
        }),
        new TableCell({
          children: [new Paragraph({
            style: "TdocHeader", alignment: "right",
            children: [
              new TextRun({ children: [PageNumber.CURRENT] }),
              new TextRun(" из "),
              new TextRun({ children: [PageNumber.TOTAL_PAGES] }),
            ],
          })],
          width: { size: 10, type: WidthType.PERCENTAGE },
          margins: { top: 0, bottom: 0, left: 0, right: 0 }, borders: noBorders,
        }),
      ] })],
      width: { size: 100, type: WidthType.PERCENTAGE }, borders: noBorders,
    })],
  })

  const docx = new Document({
    sections: [{
      properties: {
        page: {
          size: { width: 11906, height: 16838 },
          margin: {
            top: mmToTwip(theme.margins[0]), right: mmToTwip(theme.margins[1]),
            bottom: mmToTwip(theme.margins[2]), left: mmToTwip(theme.margins[3]),
            header: mmToTwip(theme.headerDistance), footer: mmToTwip(theme.headerDistance),          },
        },
      },
      headers: { default: header },
      children: blocks,
    }],
    // Populate cached TOC/PAGEREF values before LibreOffice renders the PDF.
    pageNumbers: (body, context) => {
      // Insert the missing PAGEREF separator before docx's estimator fills cached page values.
      repairPageReferenceFieldsInBody(body)
      return estimatePageNumbersWith({ guess: true })(body, context)
    },
    styles: {
      default: {
        document: {
          run: { font: theme.font, size: ptToHalfPoint(theme.fontSize), color: theme.color.replace("#", "") },
          paragraph: { spacing: { after: 120, line: 240, lineRule: "exact" } },
        },
        heading1: {
          run: { font: theme.font, size: 30, bold: true, color: "000000" },
          paragraph: { indent: { left: ptToTwip(parseFloat(theme.headings.get(1)?.indent ?? "0")) }, spacing: { before: 720, after: 200, line: 276, lineRule: "auto" }, keepNext: true, keepLines: true },
        },
        heading2: {
          run: { font: theme.font, size: 22, bold: true, color: "000000" },
          paragraph: { indent: { left: ptToTwip(parseFloat(theme.headings.get(2)?.indent ?? "0")) }, spacing: { before: 240, after: 120, line: 240, lineRule: "exact" }, keepNext: true, keepLines: true },
        },
        heading3: {
          run: { font: theme.font, size: 22, bold: true, color: "000000" },
          paragraph: { indent: { left: ptToTwip(parseFloat(theme.headings.get(3)?.indent ?? "0")) }, spacing: { after: 120, line: 240, lineRule: "exact" }, keepNext: true, keepLines: true },
        },
        heading4: {
          run: { font: theme.font, size: 22, bold: true, color: "000000" },
          paragraph: { indent: { left: ptToTwip(parseFloat(theme.headings.get(4)?.indent ?? "0")) }, spacing: { after: 120, line: 240, lineRule: "exact" }, keepNext: true, keepLines: true },
        },
        heading5: {
          run: { font: theme.font, size: 22, bold: true, color: "000000" },
          paragraph: { indent: { left: ptToTwip(parseFloat(theme.headings.get(5)?.indent ?? "0")) }, spacing: { after: 120, line: 240, lineRule: "exact" }, keepNext: true, keepLines: true },
        },
        heading6: {
          run: { font: theme.font, size: 22, bold: true, color: "000000" },
          paragraph: { indent: { left: ptToTwip(parseFloat(theme.headings.get(6)?.indent ?? "0")) }, spacing: { after: 120, line: 240, lineRule: "exact" }, keepNext: true, keepLines: true },
        },
      },
      paragraphStyles: [
        {
          id: "TdocDocumentTitle", name: "Заголовок документа", basedOn: "Normal", next: "Normal",
          run: { font: theme.font, size: 30, bold: true, color: "000000" },
          paragraph: { spacing: { before: 720, after: 200, line: 276, lineRule: "auto" }, keepNext: true, keepLines: true },
        },
        {
          id: "TdocBody", name: "Текст сплошной", basedOn: "Normal", next: "Normal",
          run: { font: theme.font, size: ptToHalfPoint(theme.fontSize), color: theme.color.replace("#", "") },
          paragraph: { alignment: "both", indent: { firstLine: ptToTwip(theme.bodyFirstLine) },
            spacing: { after: ptToTwip(theme.bodyAfter), line: ptToTwip(theme.bodyLine), lineRule: "exact" } },
        },
        {
          id: "TdocImage", name: "Картинка.Центр", basedOn: "Normal",
          run: { font: theme.font, size: ptToHalfPoint(theme.fontSize) },
          paragraph: { alignment: "center", spacing: { before: 200, after: 360, line: 276, lineRule: "auto" }, keepLines: true },
        },
        {
          id: "TdocFigureCaption", name: "Название рисунка", basedOn: "Normal", next: "TdocBody",
          run: { font: theme.font, size: ptToHalfPoint(theme.figureCaptionSize), color: "000000" },
          paragraph: { alignment: "center", spacing: { before: ptToTwip(theme.figureCaptionBefore), after: ptToTwip(theme.figureCaptionAfter) }, keepNext: true },
        },
        {
          id: "TdocTableCaption", name: "Название таблицы", basedOn: "Normal", next: "TdocBody",
          run: { font: theme.font, size: ptToHalfPoint(theme.tableCaptionSize), color: "000000" },
          paragraph: { alignment: "right", spacing: { before: ptToTwip(theme.tableCaptionBefore), after: ptToTwip(theme.tableCaptionAfter) }, keepNext: true },
        },
        {
          id: "TdocTableText", name: "Таблица текст", basedOn: "Normal",
          run: { font: theme.font, size: ptToHalfPoint(theme.tableFontSize), color: "000000" },
          paragraph: { spacing: { before: 60, after: 60 } },
        },
        {
          id: "TdocTableHeader", name: "Таблица заголовок", basedOn: "TdocTableText",
          run: { font: theme.font, size: ptToHalfPoint(theme.tableFontSize), bold: true, color: theme.tableHeaderColor.replace("#", "") },
          paragraph: { alignment: "center", spacing: { before: 60, after: 60 }, keepNext: true },
        },
        {
          id: "TdocList", name: "Список перечисление", basedOn: "Normal",
          run: { font: theme.font, size: ptToHalfPoint(theme.fontSize), color: theme.color.replace("#", "") },
          paragraph: { spacing: { after: 60, line: ptToTwip(theme.bodyLine), lineRule: "exact" } },
        },
        {
          id: "TdocSubheading", name: "Подзаголовок без номера", basedOn: "Normal",
          run: { font: theme.font, size: 22, bold: true, color: "000000" },
          paragraph: { spacing: { after: 120, line: 240, lineRule: "exact" }, keepNext: true, keepLines: true },
        },
        {
          id: "TdocContentsTitle", name: "Заголовок содержания", basedOn: "Normal",
          run: { font: theme.font, size: 30, bold: true, color: "000000" },
          paragraph: { spacing: { before: 720, after: 200, line: 276, lineRule: "auto" }, keepNext: true, keepLines: true },
        },
        {
          id: "TdocHeader", name: "Колонтитул", basedOn: "Normal",
          run: { font: theme.font, size: ptToHalfPoint(theme.headerFontSize), color: "000000" },
          paragraph: { spacing: { after: 0 }, indent: { firstLine: 0 } },
        },
      ],
    },
  })
  const packed = await Packer.toBlob(docx)
  return await applyFigureHeaderMathColor(packed)
}
function bookmarkParagraph(id: string): Paragraph {
  return new Paragraph({
    children: [uniqueBookmark({ id, children: [new TextRun("")] })],
    spacing: { before: 0, after: 0 },
  })
}

function normalizeComplexFieldRuns(parsed: XMLDocument, wNs: string): void {
  const instructions = [...parsed.getElementsByTagNameNS(wNs, "instrText")]
  for (const instruction of instructions) {
    const fieldRun = instruction.parentElement
    if (!fieldRun || fieldRun.localName !== "r") continue
    const children = [...fieldRun.children] as Element[]
    const hasFieldChar = children.some(child => child.localName === "fldChar")
    if (!hasFieldChar) continue
    const runChildren = children.filter(child => child.localName !== "rPr")
    if (runChildren.length < 2) continue
    const parent = fieldRun.parentNode
    if (!parent) continue
    const runProperties = children.find(child => child.localName === "rPr")
    const replacements = runChildren.map(child => {
      const run = parsed.createElementNS(wNs, "w:r")
      if (runProperties) run.appendChild(runProperties.cloneNode(true))
      run.appendChild(child.cloneNode(true))
      return run
    })
    const next = fieldRun.nextSibling
    for (const run of replacements) parent.insertBefore(run, next)
    parent.removeChild(fieldRun)
  }
}

async function applyFigureHeaderMathColor(blob: Blob): Promise<Blob> {
  const zip = await JSZip.loadAsync(blob)
  const documentFile = zip.file("word/document.xml")
  if (!documentFile) return blob
  const xml = await documentFile.async("string")
  const parsed = new DOMParser().parseFromString(xml, "application/xml")
  if (parsed.querySelector("parsererror")) throw new Error("Не удалось обработать DOCX XML для оформления формул.")
  const wNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  const mNs = "http://schemas.openxmlformats.org/officeDocument/2006/math"
  const w = (name: string) => "w:" + name

  // Word expects complex-field control characters and instructions in distinct runs.
  // The docx package groups TOC/PAGEREF components into one run; normalize them
  // before serializing document.xml so Word does not treat the field as corrupt.
  normalizeComplexFieldRuns(parsed, wNs)

  const cells = [...parsed.getElementsByTagNameNS(wNs, "tc")]
  for (const cell of cells) {
    const fill = cell.getElementsByTagNameNS(wNs, "shd").item(0)?.getAttributeNS(wNs, "fill")
    if (fill?.toUpperCase() !== "808080" && fill?.toUpperCase() !== "7F7F7F") continue
    const formulas = [...cell.getElementsByTagNameNS(mNs, "oMath"), ...cell.getElementsByTagNameNS(mNs, "oMathPara")]
    for (const formula of formulas) {
      for (const run of [...formula.getElementsByTagNameNS(mNs, "r")]) {
        let properties = run.getElementsByTagNameNS(mNs, "rPr").item(0)
        if (!properties) { properties = parsed.createElementNS(mNs, "m:rPr"); run.insertBefore(properties, run.firstChild) }
        let control = properties.getElementsByTagNameNS(mNs, "ctrlPr").item(0)
        if (!control) { control = parsed.createElementNS(mNs, "m:ctrlPr"); properties.appendChild(control) }
        let runProperties = control.getElementsByTagNameNS(wNs, "rPr").item(0)
        if (!runProperties) { runProperties = parsed.createElementNS(wNs, "w:rPr"); control.appendChild(runProperties) }
        let color = runProperties.getElementsByTagNameNS(wNs, "color").item(0)
        if (!color) { color = parsed.createElementNS(wNs, "w:color"); runProperties.appendChild(color) }
        color.setAttributeNS(wNs, w("val"), "FFFFFF")
        let bold = runProperties.getElementsByTagNameNS(wNs, "b").item(0)
        if (!bold) { bold = parsed.createElementNS(wNs, "w:b"); runProperties.appendChild(bold) }
        bold.setAttributeNS(wNs, w("val"), "1")
      }
    }
  }
  zip.file("word/document.xml", new XMLSerializer().serializeToString(parsed))

  // Do not ask Word to refresh fields automatically on open. The TOC already
  // contains cached entries, and all page/heading references are internal.
  const settingsFile = zip.file("word/settings.xml")
  if (settingsFile) {
    const settingsXml = await settingsFile.async("string")
    const settings = new DOMParser().parseFromString(settingsXml, "application/xml")
    if (settings.querySelector("parsererror")) throw new Error("Не удалось проверить настройки полей DOCX.")
    for (const updateFields of [...settings.getElementsByTagNameNS(wNs, "updateFields")]) {
      updateFields.parentNode?.removeChild(updateFields)
    }
    zip.file("word/settings.xml", new XMLSerializer().serializeToString(settings))
  }
  return await zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" })
}
function isFigureCaptionCell(cell: Element): boolean {
  const text = (cell.textContent ?? "").replace(/[\u00a0\u202f]/g, " ").trim()
  // Require a numbered caption at the start of the cell; incidental mentions do not classify a table.
  return /^(?:Рис(?:унок)?\s*\.?\s*)\d+\b/i.test(text)
}

function isFigureTable(table: Element): boolean {
  // A figure table needs both an image and a dedicated, numbered caption cell.
  // Image-only tables without a "Рис." caption keep standard table styling.
  return Boolean(table.querySelector("img")) &&
    [...table.querySelectorAll("td, th")].some(isFigureCaptionCell)
}

async function htmlToDocxBlocks(html: string, doc: Doc, includeImages: boolean, theme: Theme, headingOffset = 0, skipTitleHeading = false, pdfMode = false): Promise<any[]> {
  const parsed = new DOMParser().parseFromString(`<main>${html}</main>`, "text/html")
  const main = parsed.querySelector("main")!
  const result: any[] = []
  let titleHeadingSkipped = false
  for (const node of [...main.children]) {
    const tag = node.tagName.toLowerCase()
    if (/^h[1-6]$/.test(tag)) {
      const level = Number(tag[1])
      const headingText = node.textContent?.trim() ?? ""
      if (skipTitleHeading && !titleHeadingSkipped && level === 1 &&
        headingText.toLocaleLowerCase() === doc.title.trim().toLocaleLowerCase()) {
        titleHeadingSkipped = true
        continue
      }
      const effectiveLevel = level + headingOffset
      const headingRuns = await inlineRuns(node, doc, includeImages, true)
      result.push(new Paragraph({
        children: headingRuns.length ? headingRuns : [new TextRun(headingText)],
        ...(effectiveLevel <= 6 ? { heading: headingLevel(effectiveLevel) } : { style: "TdocSubheading" }),
      }))
    } else if (tag === "p" || tag === "blockquote" || tag === "pre") {
      const runs = await inlineRuns(node, doc, includeImages, Boolean(node.id))
      const paragraphText = node.textContent?.trim() ?? ""
      if (!paragraphText && !runs.length) continue
      const paragraphStyle = node.querySelector("img")
        ? "TdocImage"
        : /^таблица\s+\d/i.test(paragraphText)
          ? "TdocTableCaption"
          : /^рис(?:унок)?\s*\.?\s*\d/i.test(paragraphText)
            ? "TdocFigureCaption"
            : "TdocBody"
      result.push(new Paragraph({
        style: paragraphStyle,
        children: runs.length ? runs : [new TextRun(node.textContent ?? "")],
        indent: tag === "blockquote" ? { left: 500 } : undefined,
      }))
    } else if (tag === "ul" || tag === "ol") {
      const items = [...node.querySelectorAll(":scope > li")]
      for (let itemIndex = 0; itemIndex < items.length; itemIndex++) {
        const runs = await inlineRuns(items[itemIndex], doc, includeImages, Boolean(items[itemIndex].id))
        if (!runs.length && !(items[itemIndex].textContent ?? "").trim()) continue
        if (tag === "ol") runs.unshift(new TextRun({ text: `${itemIndex + 1}. `, font: theme.font, size: ptToHalfPoint(theme.fontSize) }))
        else runs.unshift(new TextRun({ text: "• ", font: theme.font, size: ptToHalfPoint(theme.fontSize) }))
        result.push(new Paragraph({
          style: "TdocList", children: runs,
          indent: { left: ptToTwip(18), hanging: ptToTwip(9) },
        }))
      }
    } else if (tag === "table") {
      const rows: TableRow[] = []
      const tableRows = [...node.querySelectorAll(":scope > thead > tr, :scope > tbody > tr, :scope > tr")]
      const figureTable = isFigureTable(node)
      const columnCount = Math.max(1, ...tableRows.map(tr => [...tr.children].reduce((sum, cell) => sum + Math.max(1, Number((cell as HTMLTableCellElement).colSpan || 1)), 0)))
      // Give formula-heavy columns additional width instead of forcing long
      // Office Math expressions into the same width as short label columns.
      const columnDemand = Array(columnCount).fill(1) as number[]
      if (tableRows.some(tr => tr.querySelector(".katex"))) {
        for (const tr of tableRows) {
          let demandIndex = 0
          for (const cell of [...tr.children].filter((el): el is HTMLTableCellElement => /^(TH|TD)$/.test(el.tagName))) {
            const span = Math.max(1, cell.colSpan || 1)
            const latexLength = [...cell.querySelectorAll('annotation[encoding="application/x-tex"]')]
              .reduce((sum, annotation) => sum + (annotation.textContent?.trim().length ?? 0), 0)
            if (latexLength) {
              const demand = Math.min(3, Math.max(1, latexLength / 18))
              for (let column = demandIndex; column < Math.min(columnCount, demandIndex + span); column++) {
                columnDemand[column] = Math.max(columnDemand[column], demand / span)
              }
            }
            demandIndex += span
          }
        }
      }
      const totalDemand = columnDemand.reduce((sum, value) => sum + value, 0)
      const columnWidths = columnDemand.map(value => value / totalDemand * 100)
      for (const tr of tableRows) {
        const cells: TableCell[] = []
        let columnIndex = 0
        for (const cell of [...tr.children].filter((el): el is HTMLTableCellElement => /^(TH|TD)$/.test(el.tagName))) {
          const colspan = Math.max(1, cell.colSpan || 1)
          const rowspan = Math.max(1, cell.rowSpan || 1)
          const cellWidth = Math.max(1, columnWidths.slice(columnIndex, columnIndex + colspan).reduce((sum, width) => sum + width, 0))
          const isHeaderCell = cell.tagName === "TH"
          const runs = await inlineRuns(
            cell, doc, includeImages, true,
            Math.max(1, Math.floor(612 * cellWidth / 100)),
            isHeaderCell ? { bold: true, color: theme.tableHeaderColor.replace("#", "") } : undefined,
            pdfMode,
          )
          const containsImage = Boolean(cell.querySelector("img"))
          const isFigureCaption = figureTable && isFigureCaptionCell(cell)
          const cellStyle = containsImage ? "TdocImage" : isFigureCaption ? "TdocFigureCaption" : isHeaderCell ? "TdocTableHeader" : "TdocTableText"
          const paragraphs = runs.length
            ? [new Paragraph({
                style: cellStyle,
                children: runs,
                alignment: figureTable || containsImage || isHeaderCell ? "center" : undefined,
                keepNext: figureTable && containsImage,
                keepLines: figureTable && (containsImage || isFigureCaption),
              })]
            : [new Paragraph({
                style: cellStyle,
                text: cell.textContent ?? "",
                alignment: figureTable || isHeaderCell ? "center" : undefined,
                keepLines: figureTable && isFigureCaption,
              })]
          cells.push(new TableCell({
            children: paragraphs,
            width: { size: cellWidth, type: WidthType.PERCENTAGE },
            columnSpan: colspan,
            rowSpan: rowspan,
            margins: figureTable ? { top: 0, bottom: 0, left: 0, right: 0 } : {
              top: ptToTwip(parseFloat(theme.tablePadding)),
              bottom: ptToTwip(parseFloat(theme.tablePadding)),
              left: ptToTwip(parseFloat(theme.tablePadding)),
              right: ptToTwip(parseFloat(theme.tablePadding)),
            },
            verticalAlign: "center",
            // Figure cells explicitly stay white even if a Word table style supplies a grey default.
            shading: figureTable ? { fill: "FFFFFF" } : isHeaderCell ? { fill: theme.tableHeader.replace("#", "") } : undefined,
            // Explicit cell-level borders override Word's default table style.
            borders: figureTable
              ? Object.fromEntries(["top", "bottom", "left", "right", "insideHorizontal", "insideVertical"].map(edge => [
                  edge, { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
                ])) as any
              : undefined,
          }))
          columnIndex += colspan
        }
        rows.push(new TableRow({
          children: cells,
          cantSplit: true,
          // Repeat only a real header row of a standard table. Figure layouts
          // (captioned with "Рис.") deliberately never repeat their image row.
          tableHeader: !figureTable && tr === tableRows[0] &&
            [...tr.children].some(el => el.tagName === "TH"),
        }))
      }
      if (node.id) result.push(bookmarkParagraph(node.id))
      if (rows.length) {
        result.push(new Table({
          rows,
          width: { size: 100, type: WidthType.PERCENTAGE },
          borders: figureTable
            ? Object.fromEntries(["top", "bottom", "left", "right", "insideHorizontal", "insideVertical"].map(edge => [edge, { style: BorderStyle.NONE, size: 0, color: "FFFFFF" }])) as any
            : Object.fromEntries(["top", "bottom", "left", "right", "insideHorizontal", "insideVertical"].map(edge => [edge, { style: BorderStyle.SINGLE, size: 4, color: theme.tableBorder.replace("#", "") }])) as any,
        }))
        result.push(new Paragraph({ text: "", spacing: { before: 0, after: 0, line: 240, lineRule: "exact" } }))
      }
    } else if (tag === "hr") result.push(new Paragraph({ text: " " }))
    else if (node.textContent?.trim()) result.push(new Paragraph({ text: node.textContent.trim() }))
  }
  return result
}

function safeExternalHref(value: string, doc: Doc): string | undefined {
  // Some source pages contain malformed HTML copied into Markdown link targets.
  // Never write markup fragments or unsupported schemes into DOCX relationships.
  const cleaned = value.trim()
    .replace(/<[^>]*$/s, "")
    .replace(/<span\b[\s\S]*$/i, "")
    .replace(/&lt;span\\b[\\s\\S]*$/i, "")
    .trim()
  if (!cleaned) return undefined
  try {
    const base = new URL(doc.url, location.origin)
    const resolved = new URL(cleaned, base)
    if (!["http:", "https:", "mailto:", "tel:"].includes(resolved.protocol)) return undefined
    return resolved.href
  } catch {
    return undefined
  }
}

async function inlineRuns(
  node: Element, doc: Doc, includeImages: boolean, includeRootBookmark = false,
  maxImageWidthPx = 624, textOverrides?: { bold?: boolean; color?: string }, plainMathInTables = false,
): Promise<any[]> {
  const runs: any[] = []
  if (includeRootBookmark && node.id) runs.push(uniqueBookmark({ id: node.id, children: [new TextRun("")] }))
  const visit = async (current: Node, flags = { bold: false, italic: false, code: false }, isRoot = false) => {
    if (current.nodeType === Node.TEXT_NODE) {
      const value = current.textContent ?? ""
      if (value) runs.push(new TextRun({
        text: value,
        bold: flags.bold || textOverrides?.bold || undefined,
        italics: flags.italic || undefined,
        color: textOverrides?.color,
        font: flags.code ? "Consolas" : undefined,
      }))
      return
    }
    if (!(current instanceof Element)) return
    const tag = current.tagName.toLowerCase()
    if (!isRoot && current.id) runs.push(uniqueBookmark({ id: current.id, children: [new TextRun("")] }))
    if (current.classList.contains("katex")) {
      const annotation = current.querySelector('annotation[encoding="application/x-tex"]')
      const latex = annotation?.textContent?.trim() || current.textContent?.trim() || ""
      const mathParts = latexToMathComponents(latex, textOverrides)
      // LibreOffice places simple inline Office Math runs too low inside table cells.
      // Use Unicode text for simple table formulas in PDF output; keep stacked fractions
      // as native Office Math. Header formulas use styled text so their white/bold
      // appearance survives the DOCX-to-PDF conversion engine as well.
      const plainHeaderMath = Boolean(textOverrides)
      const plainPdfTableMath = plainMathInTables && !/^\\frac\\s*/.test(latex)
      if (plainHeaderMath || plainPdfTableMath) {
        const plainText = latexToWordMath(latex)
        if (plainText) runs.push(new TextRun({
          text: plainText,
          italics: true,
          bold: textOverrides?.bold || undefined,
          color: textOverrides?.color,
        }))
      } else if (mathParts.length) {
        runs.push(new DocxMath({ children: mathParts }))
      }
      return
    }
    if (tag === "a") {
      const href = current.getAttribute("href") ?? ""
      const text = current.textContent ?? href
      if (/^#tdoc_/i.test(href)) runs.push(new InternalHyperlink({ anchor: href.slice(1), children: [new TextRun({ text, color: "0563C1", underline: {} })] }))
      else {
        const externalHref = safeExternalHref(href, doc)
        if (externalHref) runs.push(new ExternalHyperlink({ link: externalHref, children: [new TextRun({ text, color: "0563C1", underline: {} })] }))
        else runs.push(new TextRun({ text }))
      }
      return
    }
    if (tag === "img" && includeImages) {
      const src = current.getAttribute("src") ?? ""
      try {
        const candidates = resolveAssetCandidates(src, doc)
        let response: Response | undefined
        let lastStatus = "network error"
        for (const candidate of candidates) {
          try {
            const attempt = await fetch(candidate, { mode: "cors", credentials: "same-origin", cache: "no-store" })
            if (attempt.ok) { response = attempt; break }
            lastStatus = String(attempt.status)
          } catch (error) {
            lastStatus = error instanceof Error ? error.message : String(error)
          }
        }
        if (!response) throw new Error(`${candidates.join(" | ")} (${lastStatus})`)
        const blob = await response.blob()
        const objectUrl = URL.createObjectURL(blob)
        try {
          const image = new Image()
          image.src = objectUrl
          await image.decode()
          // The corporate template specifies 200 dpi and recommends keeping
          // an illustration within half an A4 page. docx measures ImageRun
          // dimensions at 96 dpi, so scale the pixel dimensions accordingly.
          const maxPhysicalWidthPx = Math.min(624, maxImageWidthPx)
          const maxRasterWidth = Math.round(maxPhysicalWidthPx * 200 / 96)
          const maxRasterHeight = maxImageWidthPx < 600 ? 470 : 1170 // ~60 mm in table cells; 148.5 mm for figures
          const factor = Math.min(1, maxRasterWidth / image.naturalWidth, maxRasterHeight / image.naturalHeight)
          const canvas = document.createElement("canvas")
          canvas.width = Math.max(1, Math.round(image.naturalWidth * factor))
          canvas.height = Math.max(1, Math.round(image.naturalHeight * factor))
          const context = canvas.getContext("2d")!
          context.fillStyle = "#ffffff"
          context.fillRect(0, 0, canvas.width, canvas.height)
          context.drawImage(image, 0, 0, canvas.width, canvas.height)
          const png = await new Promise<Blob>((resolve, reject) => canvas.toBlob((value) => value ? resolve(value) : reject(new Error("PNG conversion failed")), "image/png"))
          const bytes = new Uint8Array(await png.arrayBuffer())
          // Keep each figure image within the printable A4 area (with margins),
          // and force it onto its own line so multiple images never sit side by side
          // or visually collide with the caption that follows.
          // Fit the complete image into the printable page area.
          if (runs.length) runs.push(new TextRun({ break: 1 }))
          runs.push(new ImageRun({
            type: "png",
            data: bytes,
            transformation: {
              width: Math.max(1, canvas.width * 96 / 200),
              height: Math.max(1, canvas.height * 96 / 200),
            },
          }))
          runs.push(new TextRun({ break: 1 }))
        } finally { URL.revokeObjectURL(objectUrl) }
      } catch (error) {
        console.warn("TDOC Export: не удалось встроить изображение", src, error)
        // Make missing assets visible in Word rather than silently dropping them.
        runs.push(new TextRun({ text: "[Изображение не удалось загрузить: " + (current.getAttribute("alt") || src) + "]", color: "C00000" }))
      }
      return
    }
    const next = {
      bold: flags.bold || ["strong", "b"].includes(tag),
      italic: flags.italic || ["em", "i"].includes(tag),
      code: flags.code || tag === "code",
    }
    for (const child of [...current.childNodes]) await visit(child, next, false)
  }
  for (const child of [...node.childNodes]) await visit(child, undefined, false)
  return runs
}

function latexToMathComponents(source: string, textOverrides?: { bold?: boolean; color?: string }): any[] {
  const mathRun = (text: string) => textOverrides?.bold
    ? new MathRun({ text, style: "bold" as const })
    : new MathRun(text)
  // Preserve a real stacked Office Math fraction instead of flattening
  // \frac{Uном}{\sqrt{3}} into the plain-text form Uном/√(3).
  const input = source.trim()
  const fraction = input.match(/^\\frac\s*/)
  if (fraction) {
    const readGroup = (start: number): [string, number] => {
      let index = start
      while (/\s/.test(input[index] ?? "")) index++
      if (input[index] !== "{") return [input[index] ?? "", index + 1]
      const begin = ++index
      let depth = 1
      while (index < input.length && depth > 0) {
        if (input[index] === "{") depth++
        else if (input[index] === "}") depth--
        index++
      }
      return [input.slice(begin, depth === 0 ? index - 1 : index), index]
    }
    const [numerator, afterNumerator] = readGroup(fraction[0].length)
    const [denominator, afterDenominator] = readGroup(afterNumerator)
    if (numerator && denominator && !input.slice(afterDenominator).trim()) {
      return [new MathFraction({
        numerator: [mathRun(latexToWordMath(numerator))],
        denominator: [mathRun(latexToWordMath(denominator))],
      })]
    }
  }
  return [mathRun(latexToWordMath(input))]
}

function latexToWordMath(source: string): string {
  const greek: Record<string, string> = {
    alpha:"α", beta:"β", gamma:"γ", delta:"δ", epsilon:"ε", theta:"θ",
    lambda:"λ", mu:"μ", pi:"π", rho:"ρ", sigma:"σ", phi:"φ", omega:"ω",
    Gamma:"Γ", Delta:"Δ", Theta:"Θ", Lambda:"Λ", Pi:"Π", Sigma:"Σ",
    Phi:"Φ", Omega:"Ω",
  }
  const symbols: Record<string, string> = {
    cdot:"·", times:"×", div:"÷", pm:"±", mp:"∓", leq:"≤", geq:"≥",
    neq:"≠", approx:"≈", infty:"∞", to:"→", rightarrow:"→",
    leftarrow:"←", degree:"°", sum:"∑", int:"∫", partial:"∂",
  }
  const sub: Record<string, string> = {
    "0":"₀","1":"₁","2":"₂","3":"₃","4":"₄","5":"₅","6":"₆","7":"₇","8":"₈","9":"₉",
    "+":"₊","-":"₋","i":"ᵢ","n":"ₙ","p":"ₚ","t":"ₜ","a":"ₐ","e":"ₑ","k":"ₖ","m":"ₘ",
    "o":"ₒ","u":"ᵤ","x":"ₓ",
  }
  const sup: Record<string, string> = {
    "0":"⁰","1":"¹","2":"²","3":"³","4":"⁴","5":"⁵","6":"⁶","7":"⁷","8":"⁸","9":"⁹",
    "+":"⁺","-":"⁻","n":"ⁿ","i":"ⁱ",
  }
  const readGroup = (input: string, start: number): [string, number] => {
    let i = start
    while (/\s/.test(input[i] ?? "")) i++
    if (input[i] !== "{") {
      if (input[i] === "\\") {
        const command = input.slice(i + 1).match(/^[A-Za-z]+/)
        if (!command) return [input[i] ?? "", i + 1]
        const commandEnd = i + 1 + command[0].length
        if (["text", "mathrm", "mathbf", "operatorname", "mathit", "mathsf"].includes(command[0])) {
          const [, next] = readGroup(input, commandEnd)
          return [input.slice(i, next), next]
        }
        return [input.slice(i, commandEnd), commandEnd]
      }
      return [input[i] ?? "", i + 1]
    }
    const begin = ++i
    let depth = 1
    while (i < input.length && depth) {
      if (input[i] === "{") depth++
      else if (input[i] === "}") depth--
      i++
    }
    return [input.slice(begin, depth ? i : i - 1), i]
  }
  const convert = (input: string): string => {
    let out = ""
    for (let i = 0; i < input.length;) {
      if (input[i] === "\\") {
        const match = input.slice(i + 1).match(/^[A-Za-z]+/)
        if (!match) { out += input[i + 1] ?? ""; i += 2; continue }
        const command = match[0]
        i += command.length + 1
        if (command === "left" || command === "right") continue
        if (command === "frac") {
          const [numerator, next] = readGroup(input, i)
          const [denominator, after] = readGroup(input, next)
          out += convert(numerator) + "/" + convert(denominator)
          i = after
          continue
        }
        if (command === "sqrt") {
          const [radicand, next] = readGroup(input, i)
          out += "√(" + convert(radicand) + ")"
          i = next
          continue
        }
        if (["mathrm","mathbf","text","operatorname","mathit","mathsf"].includes(command)) {
          const [content, next] = readGroup(input, i)
          out += convert(content)
          i = next
          continue
        }
        out += greek[command] ?? symbols[command] ?? command
        continue
      }
      if (input[i] === "_" || input[i] === "^") {
        const isSub = input[i] === "_"
        const [part, next] = readGroup(input, i + 1)
        const map = isSub ? sub : sup
        out += [...convert(part)].map(ch => map[ch] ?? ch).join("")
        i = next
        continue
      }
      if (input[i] === "{") {
        const [part, next] = readGroup(input, i)
        out += convert(part)
        i = next
        continue
      }
      if (input[i] === "}") { i++; continue }
      if (input[i] === "~") { out += " "; i++; continue }
      out += input[i++]
    }
    return out
  }
  return convert(source.replace(/\\,/g, " ").replace(/\\;/g, " ").replace(/\\!/g, "").trim())
}
async function imageDimensions(bytes: Uint8Array, mime: string): Promise<{ width: number; height: number }> {
  const blob = new Blob([bytes.slice().buffer as ArrayBuffer], { type: mime })
  const url = URL.createObjectURL(blob)
  try {
    const image = new Image()
    image.src = url
    await image.decode()
    return { width: image.naturalWidth || 320, height: image.naturalHeight || 240 }
  } finally {
    URL.revokeObjectURL(url)
  }
}

const PDF_ENGINE_BRIDGE_URL = "https://semsig13-tech.github.io/quartz-export-pdf-engine/bridge.html"
const PDF_ENGINE_ORIGIN = new URL(PDF_ENGINE_BRIDGE_URL).origin

async function exportPdf(
  docs: Doc[], options: ExportOptions, theme: Theme, links: LinkContext,
  previewWindow: Window,
) {
  // Always convert the exact intermediate DOCX produced by the Word export path.
  renderPdfProgress(previewWindow, "Подготавливаем документ Word…")
  const docxBlob = await buildDocxBlob(docs, options, theme, links, true)
  renderPdfProgress(previewWindow, "Документ подготовлен. Запускаем PDF-конвертер…")
  const pdfBlob = await convertDocxToPdf(docxBlob, makeFilename(docs, "docx"), (stage) => renderPdfProgress(previewWindow, stage))
  showPdfPreview(previewWindow, pdfBlob, makeFilename(docs, "pdf"))
}

async function convertDocxToPdf(docx: Blob, filename: string, onStage: (message: string) => void = () => {}): Promise<Blob> {
  const iframe = document.createElement("iframe")
  iframe.title = "TDOC PDF conversion engine"
  iframe.style.display = "none"
  const id = `tdoc-pdf-${Date.now()}-${Math.random().toString(36).slice(2)}`
  const bytes = await docx.arrayBuffer()
  return new Promise<Blob>((resolve, reject) => {
    let settled = false
    const cleanup = () => {
      clearTimeout(timer)
      window.removeEventListener("message", onMessage)
      iframe.remove()
    }
    const finish = (callback: (value: any) => void, value: any) => {
      if (settled) return
      settled = true
      cleanup()
      callback(value)
    }
    const timer = window.setTimeout(() => finish(reject, new Error("Истекло время ожидания конвертации PDF. Проверьте подключение к движку и повторите попытку.")), 10 * 60 * 1000)
    const onMessage = (event: MessageEvent) => {
      if (event.source !== iframe.contentWindow || event.origin !== PDF_ENGINE_ORIGIN || !event.data) return
      const data = event.data
      if (data.type === "tdoc-pdf-ready") {
        onStage("Конвертер готов. Передаём ему документ…")
        iframe.contentWindow?.postMessage({ type: "tdoc-pdf-convert", id, name: filename, bytes }, PDF_ENGINE_ORIGIN, [bytes])
      } else if (data.type === "tdoc-pdf-result" && data.id === id) {
        onStage("PDF сформирован. Открываем предпросмотр…")
        finish(resolve, new Blob([data.bytes], { type: "application/pdf" }))
      } else if (data.type === "tdoc-pdf-error" && data.id === id) {
        finish(reject, new Error(data.error || "LibreOffice не смог преобразовать DOCX в PDF."))
      }
    }
    window.addEventListener("message", onMessage)
    onStage("LibreOffice преобразует документ в PDF. Это может занять некоторое время…")
    iframe.src = `${PDF_ENGINE_BRIDGE_URL}?parentOrigin=${encodeURIComponent(location.origin)}`
    document.body.appendChild(iframe)
    iframe.addEventListener("error", () => finish(reject, new Error("Не удалось загрузить PDF-движок. Проверьте доступность GitHub Pages.")), { once: true })
  })
}

function renderPdfProgress(previewWindow: Window, message: string) {
  if (previewWindow.closed) return
  const doc = previewWindow.document
  if (!doc.getElementById("tdoc-pdf-progress")) {
    doc.open()
    doc.write(`<!doctype html><html lang="ru"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Формирование PDF</title><style>
*{box-sizing:border-box}body{margin:0;min-height:100vh;display:grid;place-items:center;background:#f3f5f6;color:#26332f;font:16px Arial,sans-serif}
main{width:min(560px,calc(100% - 40px));padding:32px;background:#fff;border:1px solid #dce4e0;border-radius:14px;box-shadow:0 12px 36px #193b2d12}
h1{font-size:21px;margin:0 0 18px}p{line-height:1.55;color:#58665f;margin:0}
.track{height:7px;margin:24px 0 14px;background:#e7eeea;border-radius:9px;overflow:hidden}
.bar{height:100%;width:35%;background:#33856E;border-radius:9px;animation:tdoc-progress 1.4s ease-in-out infinite alternate}
@keyframes tdoc-progress{from{transform:translateX(-20%)}to{transform:translateX(190%)}}
small{color:#7a8781}
</style></head><body><main id="tdoc-pdf-progress"><h1>Формируем PDF-документ</h1><p id="tdoc-pdf-progress-status"></p><div class="track"><div class="bar"></div></div><small>Пожалуйста, не закрывайте это окно.</small></main></body></html>`)
    doc.close()
  }
  const status = doc.getElementById("tdoc-pdf-progress-status")
  if (status) status.textContent = message
}

function showPdfPreview(previewWindow: Window, pdf: Blob, filename: string) {
  const url = URL.createObjectURL(pdf)
  const safeName = escapeHtml(filename)
  const html = `<!doctype html>
<html lang="ru"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>${safeName}</title>
<style>
*{box-sizing:border-box}html,body{height:100%;margin:0;font:14px Arial,sans-serif;background:#e9ecef}
.toolbar{height:56px;display:flex;align-items:center;gap:12px;padding:0 18px;background:#fff;border-bottom:1px solid #d6dbe0}
.toolbar strong{flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
button{border:0;border-radius:6px;padding:9px 16px;background:#33856E;color:#fff;font-weight:600;cursor:pointer}
button.secondary{background:#68737d}iframe{display:block;width:100%;height:calc(100% - 56px);border:0;background:#fff}
</style></head><body>
<div class="toolbar"><strong>${safeName}</strong>
<button id="save">Скачать PDF</button><button class="secondary" id="close">Закрыть</button></div>
<iframe title="Предпросмотр PDF" src="${url}"></iframe>
<script>
const pdfUrl=${JSON.stringify(url)}, fileName=${JSON.stringify(filename)};
document.getElementById("save").addEventListener("click",()=>{const a=document.createElement("a");a.href=pdfUrl;a.download=fileName;a.click()});
document.getElementById("close").addEventListener("click",()=>window.close());
window.addEventListener("beforeunload",()=>URL.revokeObjectURL(pdfUrl));
</script></body></html>`
  previewWindow.document.open()
  previewWindow.document.write(html)
  previewWindow.document.close()
}

function headingLevel(level: number) {
  return [
    HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3,
    HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6,
  ][Math.max(1, Math.min(level, 6)) - 1]
}
function mmToTwip(mm: number) { return Math.round(mm * 56.6929) }
function ptToTwip(pt: number) { return Math.round(pt * 20) }
function ptToHalfPoint(value: string) { return Math.round(parseFloat(value) * 2) || 22 }
function makeFilename(docs: Doc[], extension: string) {
  const base = docs.length === 1 ? docs[0].title : `TDOC-export-${docs.length}-documents`
  return base.replace(/[\\/:*?"<>|]+/g, "-").slice(0, 100) + "." + extension
}
function downloadBlob(blob: Blob, name: string) {
  const url = URL.createObjectURL(blob)
  const anchor = document.createElement("a")
  anchor.href = url
  anchor.download = name
  anchor.click()
  setTimeout(() => URL.revokeObjectURL(url), 1000)
}
function idFor(value: string) {
  let hash = 2166136261
  for (let i = 0; i < value.length; i++) hash = Math.imul(hash ^ value.charCodeAt(i), 16777619)
  return "tdoc-" + (hash >>> 0).toString(36)
}
function escapeHtml(value: string) {
  return value.replace(/[&<>"']/g, (char) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[char]!)
}
function escapeAttr(value: string) { return escapeHtml(value) }