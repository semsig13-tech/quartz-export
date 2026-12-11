import { marked } from "marked"
import {
  Document, Packer, Paragraph, TextRun, HeadingLevel,
  ImageRun, Table, TableRow, TableCell, WidthType, BorderStyle, TableOfContents,
  ExternalHyperlink, InternalHyperlink, Bookmark, BookmarkStart, BookmarkEnd,
} from "docx"
import katex from "katex"
import { Math as DocxMath, MathRun, MathFraction, MathRadical } from "docx/math"
import html2canvas from "html2canvas"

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
    }
  }
}

type Doc = { slug: string; title: string; displayName?: string; folderNames?: string[]; folder: string; markdown: string; url: string; isIndex?: boolean; isDraft?: boolean; noteOrder?: number; folderOrder?: number }
type LinkContext = { selectedSlugs: Set<string>; bySlug: Map<string, Doc> }
type Manifest = { version: 1; generatedAt: string; siteBaseUrl: string; documents: Doc[] }
type ExportOptions = { images: boolean; toc: boolean }
type Theme = {
  margins: [number, number, number, number]
  font: string
  fontSize: string
  color: string
  headings: Map<number, { size?: string; color?: string; before?: string; after?: string }>
  tableBorder: string
  tableHeader: string
  tablePadding: string
}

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
  const observer = new MutationObserver(() => mountButton(button, cfg.toolbarSelector))
  observer.observe(document.body, { childList: true, subtree: true })
}

function mountButton(button: HTMLButtonElement, selector: string) {
  const selectors = selector.split(",").map(s => s.trim()).filter(Boolean)
  const controls = selectors.map(s => document.querySelector(s)).filter((el): el is Element => !!el)
  if (!controls.length) return

  // Find the lowest shared container for the existing toolbar controls.
  // The export row is inserted after that container, never inside search/icons.
  let toolbarContainer: Element | null = controls[0]
  while (toolbarContainer && !controls.every(el => toolbarContainer!.contains(el))) {
    toolbarContainer = toolbarContainer.parentElement
  }
  if (!toolbarContainer) return

  let row = document.getElementById("tdoc-export-row")
  if (!row) {
    row = document.createElement("div")
    row.id = "tdoc-export-row"
    row.className = "tdoc-export-row"
    toolbarContainer.insertAdjacentElement("afterend", row)
  } else if (!row.isConnected) {
    toolbarContainer.insertAdjacentElement("afterend", row)
  }

  if (button.parentElement !== row) row.append(button)
}
function injectStyles() {
  if (document.getElementById("tdoc-export-styles")) return
  const style = document.createElement("style")
  style.id = "tdoc-export-styles"
  style.textContent = `
    #tdoc-export-toolbar{display:flex;flex-direction:row;flex-wrap:wrap !important;
      box-sizing:border-box;width:100%;max-width:100%;min-width:0}
    #tdoc-export-toolbar > #tdoc-export-row{display:block;position:relative;
      box-sizing:border-box;width:100% !important;max-width:100% !important;min-width:0;
      flex:0 0 100% !important;order:999;margin:.5rem 0 0}
    .tdoc-export-trigger{display:flex;box-sizing:border-box;width:100%;height:var(--tdoc-export-height,40px);
      min-width:0;align-items:center;justify-content:center;gap:.4rem;border:1px solid var(--lightgray);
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
      /* Compact toolbar: search, theme, reader mode and export share one line. */
      #tdoc-export-toolbar{--tdoc-export-accent:#33856E;display:flex !important;
        flex-direction:row !important;flex-wrap:nowrap !important;align-items:center;
        justify-content:flex-start !important;column-gap:.5rem !important}
      #tdoc-export-toolbar .search{flex:1 1 0 !important;width:auto !important;min-width:0 !important}
      #tdoc-export-toolbar > #tdoc-export-row{
        display:flex;flex:0 0 40px !important;width:40px !important;max-width:40px !important;
        min-width:40px;margin:0 !important;padding:0;order:999;align-items:center;justify-content:center;
        transform:translateX(-10px)
      }
      #tdoc-export-button{display:flex;width:40px;height:var(--tdoc-export-height,40px);
        min-width:40px;max-width:40px;padding:0;gap:0;flex:0 0 40px;justify-content:center;
        border:0 !important;outline:0;box-shadow:none;background:transparent}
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
      <label>Формат:
        <select id="tdoc-export-format"><option value="docx">Word (.docx)</option><option value="pdf">PDF (.pdf)</option></select>
      </label>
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
    let printWindow: Window | null = null
    try {
      const options = {
        images: dialog.querySelector<HTMLInputElement>("#tdoc-export-images")!.checked,
        toc: dialog.querySelector<HTMLInputElement>("#tdoc-export-toc")!.checked,
      }
      const format = dialog.querySelector<HTMLSelectElement>("#tdoc-export-format")!.value
      // Open the print tab directly in the user gesture. Browsers block
      // window.open after awaited preparation; the original tab flow is reliable.
      if (format === "pdf") {
        printWindow = window.open("", "_blank")
        if (!printWindow) throw new Error("Браузер заблокировал окно печати. Разрешите всплывающие окна для TDOC.")
      }
      const theme = await loadTheme(cfg.themeXml)
      const linkContext = createLinkContext(selected, manifest.documents)
      if (format === "docx") {
        await exportDocx(selected, options, theme, linkContext)
        setStatus("DOCX сформирован.")
      } else {
        await exportPdf(selected, options, theme, linkContext, printWindow!, cfg.mathCss)
        setStatus("Документ подготовлен. В окне печати выберите «Сохранить как PDF».")
      }
    } catch (error) {
      printWindow?.close();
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
        '</label></div><div class="tdoc-export-children" hidden>' + renderNode(folder) + '</div></div>'
    }).join("")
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
    margins: [12, 14, 15, 14],
    font: "Arial",
    fontSize: "11pt",
    color: "#222222",
    headings: new Map(),
    tableBorder: "#B8B8B8",
    tableHeader: "#EAF0F5",
    tablePadding: "5pt",
  }
  if (!url) return theme
  try {
    const response = await fetch(url)
    if (!response.ok) return theme
    const xml = new DOMParser().parseFromString(await response.text(), "application/xml")
    if (xml.querySelector("parsererror")) return theme
    const margins = xml.querySelector("margins")
    if (margins) theme.margins = ["top", "right", "bottom", "left"].map((key, index) =>
      parseFloat(margins.getAttribute(key) ?? String(theme.margins[index]))) as Theme["margins"]
    const font = xml.querySelector("document > font")
    if (font) {
      theme.font = font.getAttribute("family") ?? theme.font
      theme.fontSize = font.getAttribute("size") ?? theme.fontSize
      theme.color = font.getAttribute("color") ?? theme.color
    }
    xml.querySelectorAll("heading").forEach((node) => {
      const level = Number(node.getAttribute("level"))
      if (level) theme.headings.set(level, {
        size: node.getAttribute("size") ?? undefined,
        color: node.getAttribute("color") ?? undefined,
        before: node.getAttribute("before") ?? undefined,
        after: node.getAttribute("after") ?? undefined,
      })
    })
    const table = xml.querySelector("table")
    if (table) {
      theme.tableBorder = table.getAttribute("border-color") ?? theme.tableBorder
      theme.tableHeader = table.getAttribute("header-background") ?? theme.tableHeader
      theme.tablePadding = table.getAttribute("cell-padding") ?? theme.tablePadding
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
  return decodeURIComponent(value).replace(/\\/g, "/").replace(/^\/+|\/+$/g, "").replace(/\.md$/i, "").toLocaleLowerCase()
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
  const sitePath = path.replace(/\.md$/i, "").replace(/\s+/g, "-")
  return new URL(sitePath + (heading ? "#" + (heading.startsWith("^") ? heading.slice(1) : headingKey(heading)) : ""), new URL(doc.url, location.origin)).href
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
  let source = withBlockMarkers.replace(/!\\[\\[([\\s\\S]*?)\\]\\]/g, (_all, payload: string) => {
    const separator = payload.match(/\\\\?\\|/)
    const splitAt = separator?.index ?? -1
    const rawTarget = (splitAt >= 0 ? payload.slice(0, splitAt) : payload).trim().replace(/\\\\+$/g, "")
    const alias = splitAt >= 0 ? payload.slice(splitAt + separator![0].length).trim() : ""
    const assetPath = rawTarget.split(/[?#]/, 1)[0]
    if (/\\.(?:png|jpe?g|gif|svg|webp|avif|bmp)$/i.test(assetPath)) {
      // Preserve the established attachment path resolver and let inlineRuns
      // embed the actual bytes into DOCX; the PDF renderer loads the same URL.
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
    // Do not leak Obsidian syntax into exported documents if a referenced
    // module is not part of this manifest; keep a usable link to the portal.
    const label = alias || rawTarget.split("#").pop()?.split("/").pop() || rawTarget
    return "[" + label + "](" + resolveWikiTarget(rawTarget, doc, links) + ")"
  })  // Wiki links may occur inside GFM tables, where the alias separator is
  // escaped as \|. Parse the whole [[...]] payload before splitting target/alias.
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
    textNode.textContent = (textNode.textContent ?? "").replace(/[ \\t]+\\^[A-Za-z0-9_-]+(?=\\s*$)/g, "")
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
  nextBookmarkNumericId = 0
  const blocks: any[] = []
  const prepared: Array<{ doc: Doc; html: string; tocEntries: any[] }> = []
  const multipleDocuments = docs.length > 1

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
      { title: doc.title, level: 1, href: docAnchor(doc.slug) },
      ...tocHeadings
        .map(heading => ({
          title: heading.textContent?.trim() ?? "",
          level: Math.min(Number(heading.tagName.slice(1)) + (multipleDocuments ? 1 : 0), 6),
          href: heading.id || headingAnchor(doc.slug, heading.textContent ?? ""),
        }))
        .filter(entry => entry.title),
    ]
    prepared.push({ doc, html, tocEntries })
  }

  if (options.toc) {
    blocks.push(new Paragraph({ text: "Содержание", heading: HeadingLevel.TITLE }))
    blocks.push(new TableOfContents("Содержание", {
      hyperlink: true,
      headingStyleRange: "1-6",
      cachedEntries: prepared.flatMap(item => item.tocEntries),
    }))
    blocks.push(new Paragraph({ pageBreakBefore: true, text: "" }))
  }

  for (let index = 0; index < prepared.length; index++) {
    const { doc, html } = prepared[index]
    if (index > 0) blocks.push(new Paragraph({ pageBreakBefore: true, text: "" }))

    // Put anchors in their own empty paragraphs instead of nesting bookmark
    // ranges inside heading runs. Word handles these standalone targets more
    // consistently when resolving w:hyperlink/@w:anchor.
    blocks.push(bookmarkParagraph(docAnchor(doc.slug)))
    blocks.push(bookmarkParagraph(headingAnchor(doc.slug, doc.title)))
    blocks.push(new Paragraph({
      heading: HeadingLevel.HEADING_1,
      children: [new TextRun(doc.title)],
      spacing: { before: 360, after: 200 },
    }))
    blocks.push(...await htmlToDocxBlocks(html, doc, options.images, theme, multipleDocuments ? 1 : 0, true))
  }

  const docx = new Document({
    sections: [{
      properties: {
        page: {
          size: { width: 11906, height: 16838 },
          margin: {
            top: mmToTwip(theme.margins[0]),
            right: mmToTwip(theme.margins[1]),
            bottom: mmToTwip(theme.margins[2]),
            left: mmToTwip(theme.margins[3]),
          },
        },
      },
      children: blocks,
    }],
    features: { updateFields: true },
    styles: { default: { document: { run: { font: theme.font, size: ptToHalfPoint(theme.fontSize), color: theme.color.replace("#", "") } } } },
  })
  downloadBlob(await Packer.toBlob(docx), makeFilename(docs, "docx"))
}

function bookmarkParagraph(id: string): Paragraph {
  return new Paragraph({
    children: [uniqueBookmark({ id, children: [new TextRun("")] })],
    spacing: { before: 0, after: 0 },
  })
}

function isFigureTable(table: Element): boolean {
  // Figure layouts can contain one or several images and may use multiple
  // columns. Treat a table as a figure layout when it contains images and
  // at least one caption explicitly marked with "Рис.".
  if (!table.querySelector("img")) return false
  // Do not use JavaScript's \\b here: it treats Cyrillic letters as non-word
  // characters, so a caption beginning with "Рис." was not detected.
  return [...table.querySelectorAll("td, th")].some(cell => /Рис\s*\./i.test(
    (cell.textContent ?? "").replace(/[\u00a0\u202f]/g, " "),
  ))
}

async function htmlToDocxBlocks(html: string, doc: Doc, includeImages: boolean, theme: Theme, headingOffset = 0, skipTitleHeading = false): Promise<any[]> {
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
      const effectiveLevel = Math.min(level + headingOffset, 6)
      const headingRuns = await inlineRuns(node, doc, includeImages)
      result.push(bookmarkParagraph(node.id || idFor(doc.slug + headingText)))
      result.push(new Paragraph({
        children: headingRuns.length ? headingRuns : [new TextRun(headingText)],
        heading: headingLevel(effectiveLevel),
        spacing: { before: ptToTwip(parseFloat(theme.headings.get(effectiveLevel)?.before ?? "10")), after: ptToTwip(parseFloat(theme.headings.get(effectiveLevel)?.after ?? "6")) },
      }))
    } else if (tag === "p" || tag === "blockquote" || tag === "pre") {
      const runs = await inlineRuns(node, doc, includeImages)
      if (node.id) result.push(bookmarkParagraph(node.id))
      result.push(new Paragraph({
        children: runs.length ? runs : [new TextRun(node.textContent ?? "")],
        indent: tag === "blockquote" ? { left: 500 } : undefined,
        alignment: node.querySelector("img") ? "center" : undefined,
        spacing: { after: 120 },
      }))
    } else if (tag === "ul" || tag === "ol") {
      const items = [...node.querySelectorAll(":scope > li")]
      for (let itemIndex = 0; itemIndex < items.length; itemIndex++) {
        const runs = await inlineRuns(items[itemIndex], doc, includeImages)
        if (tag === "ol") runs.unshift(new TextRun({ text: `${itemIndex + 1}. ` }))
        result.push(new Paragraph({ children: runs, bullet: tag === "ul" ? { level: 0 } : undefined, spacing: { after: 60 } }))
      }
    } else if (tag === "table") {
      const rows: TableRow[] = []
      const tableRows = [...node.querySelectorAll(":scope > thead > tr, :scope > tbody > tr, :scope > tr")]
      const figureTable = isFigureTable(node)
      const columnCount = Math.max(1, ...tableRows.map(tr => [...tr.children].reduce((sum, cell) => sum + Math.max(1, Number((cell as HTMLTableCellElement).colSpan || 1)), 0)))
      const columnWidth = 100 / columnCount
      for (const tr of tableRows) {
        const cells: TableCell[] = []
        for (const cell of [...tr.children].filter((el): el is HTMLTableCellElement => /^(TH|TD)$/.test(el.tagName))) {
          const colspan = Math.max(1, cell.colSpan || 1)
          const rowspan = Math.max(1, cell.rowSpan || 1)
          const cellWidth = Math.max(1, columnWidth * colspan)
          const runs = await inlineRuns(cell, doc, includeImages, true, Math.max(120, Math.floor(680 * cellWidth / 100)))
          const containsImage = Boolean(cell.querySelector("img"))
          const isFigureCaption = figureTable && /Рис\s*\./i.test((cell.textContent ?? "").replace(/[\u00a0\u202f]/g, " "))
          const paragraphs = runs.length
            ? [new Paragraph({
                children: runs,
                alignment: figureTable ? "center" : containsImage ? "center" : undefined,
                // Keep the following caption paragraph on the same page as
                // the image; Word moves the complete figure block if needed.
                keepNext: figureTable && containsImage,
                keepLines: figureTable && (containsImage || isFigureCaption),
                spacing: { before: 40, after: 40 },
              })]
            : [new Paragraph({
                text: cell.textContent ?? "",
                alignment: figureTable ? "center" : undefined,
                keepLines: figureTable && isFigureCaption,
              })]
          cells.push(new TableCell({
            children: paragraphs,
            width: { size: cellWidth, type: WidthType.PERCENTAGE },
            columnSpan: colspan,
            rowSpan: rowspan,
            margins: { top: 80, bottom: 80, left: 90, right: 90 },
            verticalAlign: "center",
            // Explicit cell-level borders override Word's default table style.
            borders: figureTable
              ? Object.fromEntries(["top", "bottom", "left", "right", "insideHorizontal", "insideVertical"].map(edge => [
                  edge, { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
                ])) as any
              : undefined,
          }))
        }
        rows.push(new TableRow({ children: cells, cantSplit: true }))
      }
      if (node.id) result.push(bookmarkParagraph(node.id))
      if (rows.length) result.push(new Table({
        rows,
        width: { size: 100, type: WidthType.PERCENTAGE },
        borders: figureTable
          ? Object.fromEntries(["top", "bottom", "left", "right", "insideHorizontal", "insideVertical"].map(edge => [edge, { style: BorderStyle.NONE, size: 0, color: "FFFFFF" }])) as any
          : Object.fromEntries(["top", "bottom", "left", "right", "insideHorizontal", "insideVertical"].map(edge => [edge, { style: BorderStyle.SINGLE, size: 1, color: theme.tableBorder.replace("#", "") }])) as any,
      }))
    } else if (tag === "hr") result.push(new Paragraph({ text: " " }))
    else if (node.textContent?.trim()) result.push(new Paragraph({ text: node.textContent.trim() }))
  }
  return result
}

async function inlineRuns(node: Element, doc: Doc, includeImages: boolean, includeRootBookmark = false, maxImageWidthPx = 680): Promise<any[]> {
  const runs: any[] = []
  if (includeRootBookmark && node.id) runs.push(uniqueBookmark({ id: node.id, children: [new TextRun("")] }))
  const visit = async (current: Node, flags = { bold: false, italic: false, code: false }, isRoot = false) => {
    if (current.nodeType === Node.TEXT_NODE) {
      const value = current.textContent ?? ""
      if (value) runs.push(new TextRun({ text: value, bold: flags.bold, italics: flags.italic, font: flags.code ? "Consolas" : undefined }))
      return
    }
    if (!(current instanceof Element)) return
    const tag = current.tagName.toLowerCase()
    if (!isRoot && current.id) runs.push(uniqueBookmark({ id: current.id, children: [new TextRun("")] }))
    if (current.classList.contains("katex")) {
      const annotation = current.querySelector('annotation[encoding="application/x-tex"]')
      const latex = annotation?.textContent?.trim() || current.textContent?.trim() || ""
      const mathParts = latexToMathComponents(latex)
      if (mathParts.length) runs.push(new DocxMath({ children: mathParts }))
      return
    }
    if (tag === "a") {
      const href = current.getAttribute("href") ?? ""
      const text = current.textContent ?? href
      if (href.startsWith("#")) runs.push(new InternalHyperlink({ anchor: href.slice(1), children: [new TextRun({ text, color: "0563C1", underline: {} })] }))
      else runs.push(new ExternalHyperlink({ link: href, children: [new TextRun({ text, color: "0563C1", underline: {} })] }))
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
          const factor = Math.min(1, 1400 / image.naturalWidth, 1800 / image.naturalHeight)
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
          const scale = Math.min(1, maxImageWidthPx / canvas.width, 900 / canvas.height)
          if (runs.some(run => run instanceof ImageRun)) runs.push(new TextRun({ break: 1 }))
          runs.push(new ImageRun({ type: "png", data: bytes, transformation: { width: Math.max(1, canvas.width * scale), height: Math.max(1, canvas.height * scale) } }))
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

function latexToMathComponents(source: string): any[] {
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
        numerator: [new MathRun(latexToWordMath(numerator))],
        denominator: [new MathRun(latexToWordMath(denominator))],
      })]
    }
  }
  return [new MathRun(latexToWordMath(input))]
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

async function exportPdf(
  docs: Doc[],
  options: ExportOptions,
  theme: Theme,
  links: LinkContext,
  printWindow: Window,
  mathCssUrl?: string,
) {
  const multipleDocuments = docs.length > 1
  const prepared = await Promise.all(docs.map(async (doc, index) => {
    const parsed = new DOMParser().parseFromString(await markdownHtml(doc, links), "text/html")
    parsed.querySelectorAll("table").forEach(table => { if (isFigureTable(table)) table.classList.add("tdoc-export-figure") })
    const titleHeading = [...parsed.querySelectorAll<HTMLElement>("h1")].find(heading =>
      heading.textContent?.trim().toLocaleLowerCase() === doc.title.trim().toLocaleLowerCase(),
    )
    titleHeading?.remove()
    // Figure tables were normalized to full-width image/caption paragraphs
    // in markdownHtml(), so DOCX and PDF now consume the same structure.

    if (multipleDocuments) {
      for (const heading of [...parsed.querySelectorAll<HTMLElement>("h1,h2,h3,h4,h5,h6")]) {
        const level = Math.min(Number(heading.tagName.slice(1)) + 1, 6)
        const replacement = parsed.createElement("h" + level)
        for (const attribute of [...heading.attributes]) replacement.setAttribute(attribute.name, attribute.value)
        replacement.innerHTML = heading.innerHTML
        heading.replaceWith(replacement)
      }
    }

    if (options.images) for (const image of [...parsed.querySelectorAll<HTMLImageElement>("img[src]")]) {
      const source = image.getAttribute("src") ?? ""
      try {
        let response: Response | undefined
        let lastError = "not found"
        for (const candidate of resolveAssetCandidates(source, doc)) {
          try {
            const attempt = await fetch(candidate, { mode: "cors", credentials: "same-origin", cache: "no-store" })
            if (attempt.ok) { response = attempt; break }
            lastError = "HTTP " + attempt.status + " " + candidate
          } catch (error) {
            lastError = error instanceof Error ? error.message : String(error)
          }
        }
        if (!response) throw new Error(lastError)
        const blob = await response.blob()
        const dataUrl = await new Promise<string>((resolve, reject) => {
          const reader = new FileReader()
          reader.onload = () => resolve(String(reader.result))
          reader.onerror = () => reject(reader.error)
          reader.readAsDataURL(blob)
        })
        image.src = dataUrl
        image.removeAttribute("srcset")
      } catch (error) {
        console.warn("TDOC Export: PDF image could not be embedded; keeping original URL", source, error)
        // Keep the original URL as a fallback instead of silently deleting content.
        image.alt = image.alt || "Изображение: " + source
      }
    }

    const tocEntries = [
      { title: doc.title, level: 1, href: docAnchor(doc.slug) },
      ...[...parsed.querySelectorAll<HTMLElement>("h1,h2,h3,h4,h5,h6")]
        .map(heading => ({
          title: heading.textContent?.trim() ?? "",
          level: Number(heading.tagName.slice(1)),
          href: heading.id,
        }))
        .filter(entry => entry.title && entry.href),
    ]

    const titleAlias = '<span id="' + escapeAttr(headingAnchor(doc.slug, doc.title)) + '"></span>'
    const section = '<section class="tdoc-export-page ' + (index ? "tdoc-export-break" : "") + '">' +
      '<h1 id="' + escapeAttr(docAnchor(doc.slug)) + '">' + titleAlias + escapeHtml(doc.title) + '</h1>' +
      parsed.body.innerHTML + '</section>'
    return { doc, section, tocEntries }
  }))

  const toc = options.toc
    ? '<nav class="tdoc-export-toc"><h1>Содержание</h1><ol>' +
      prepared.flatMap(item => item.tocEntries).map(entry =>
        '<li class="toc-level-' + entry.level + '"><a href="#' + escapeAttr(entry.href) + '">' +
        escapeHtml(entry.title) + '</a></li>',
      ).join("") +
      '</ol></nav>'
    : ""

  const css = [
    "@page{size:A4;margin:0}",
    "*{box-sizing:border-box}",
    "html,body{margin:0;padding:0}",
    'body{padding:' + theme.margins[0] + 'mm ' + theme.margins[1] + 'mm ' + theme.margins[2] + 'mm ' + theme.margins[3] + 'mm;color:' + theme.color + ';font-family:"' + theme.font + '",Arial,sans-serif;font-size:' + theme.fontSize + ';line-height:1.5}',
    'h1{font-size:' + (theme.headings.get(1)?.size ?? "20pt") + ';color:' + (theme.headings.get(1)?.color ?? "#26384A") + '}',
    'h2{font-size:' + (theme.headings.get(2)?.size ?? "16pt") + ';color:' + (theme.headings.get(2)?.color ?? "#365B78") + '}',
    'h3{font-size:' + (theme.headings.get(3)?.size ?? "13pt") + '}',
    "img{display:block;max-width:100%!important;max-height:250mm!important;width:auto!important;height:auto!important;object-fit:contain;margin:6px auto;break-inside:avoid;page-break-inside:avoid}",
    'table{border-collapse:collapse;width:100%;table-layout:fixed}td,th{border:1px solid ' + theme.tableBorder + ';padding:' + theme.tablePadding + ';vertical-align:middle;overflow-wrap:anywhere}th{background:' + theme.tableHeader + '}',
    '.tdoc-export-figure,.tdoc-export-figure tr,.tdoc-export-figure td,.tdoc-export-figure th{border:0!important;border-width:0!important;border-style:hidden!important;border-color:transparent!important;outline:0!important;box-shadow:none!important;background:transparent!important}',
    '.tdoc-export-figure{width:100%;margin:0;padding:0;border:0!important;border-collapse:collapse!important;background:transparent}',
    '.tdoc-export-figure td,.tdoc-export-figure th{ text-align:center!important;vertical-align:middle!important }',
    '.tdoc-export-figure td p,.tdoc-export-figure th p,.tdoc-export-figure td div,.tdoc-export-figure th div{ text-align:center!important }',
    '.tdoc-export-figure img{display:block;margin-left:auto!important;margin-right:auto!important}',
    "pre{white-space:pre-wrap;background:#f3f3f3;padding:8px}blockquote{border-left:3px solid #aaa;margin-left:0;padding-left:12px}",
    ".tdoc-export-break{break-before:page;page-break-before:always}",
    ".tdoc-export-toc{break-after:page;page-break-after:always}",
    ".tdoc-export-toc ol{list-style:none;margin:0;padding:0}",
    ".tdoc-export-toc li{margin:0 0 .25em}",
    ".tdoc-export-toc .toc-level-2{margin-left:1.25em}",
    ".tdoc-export-toc .toc-level-3{margin-left:2.5em}",
    ".tdoc-export-toc .toc-level-4{margin-left:3.75em}",
    ".tdoc-export-toc .toc-level-5{margin-left:5em}",
    ".tdoc-export-toc .toc-level-6{margin-left:6.25em}",
    "@media print{#tdoc-pdf-print-top,#tdoc-pdf-print-bottom{display:none!important}}",
    "a{color:inherit;text-decoration:underline}",
    "tr,img,pre{break-inside:avoid}",
    ".katex{white-space:normal}",
    ".katex-mathml{position:absolute!important;width:1px!important;height:1px!important;padding:0!important;margin:-1px!important;overflow:hidden!important;clip:rect(0,0,0,0)!important;white-space:nowrap!important;border:0!important}",
    ".katex-html{display:inline!important}",
  ].join("\n")

  const stylesheet = mathCssUrl ? '<link rel="stylesheet" href="' + escapeAttr(mathCssUrl) + '">' : ""
  const html = '<!doctype html><html><head><meta charset="utf-8"><title>' +
    escapeHtml(makeFilename(docs, "pdf")) + '</title>' + stylesheet +
    '<style>' + css + '</style></head><body>' +
    '<div id="tdoc-pdf-print-top" style="position:relative;z-index:9999;padding:12px;margin:0 0 16px;background:#33856E;color:#fff;text-align:center;font:16px Arial,sans-serif">' +
    '<button onclick="window.focus();window.print()" style="padding:10px 22px;border:0;border-radius:6px;background:#fff;color:#245f50;font-weight:600;cursor:pointer"><strong>Сохранить как PDF</strong></button>' +
    '<span style="margin-left:12px">В диалоге печати выберите «Сохранить как PDF»</span></div>' +
    toc + prepared.map(item => item.section).join("") +
    '<div id="tdoc-pdf-print-bottom" style="position:relative;z-index:9999;padding:12px;margin:16px 0 0;background:#33856E;color:#fff;text-align:center;font:16px Arial,sans-serif">' +
    '<button onclick="window.focus();window.print()" style="padding:10px 22px;border:0;border-radius:6px;background:#fff;color:#245f50;font-weight:600;cursor:pointer"><strong>Сохранить как PDF</strong></button>' +
    '<span style="margin-left:12px">В диалоге печати выберите «Сохранить как PDF»</span></div>' +
    '<script>window.addEventListener("load", async () => {' +
    'await Promise.all(Array.from(document.images).map(img => img.decode().catch(() => undefined)));' +
    'if (document.fonts && document.fonts.ready) await document.fonts.ready;' +
    'setTimeout(() => { window.focus(); window.print(); }, 350);' +
    '});<\\/script></body></html>'

  printWindow.document.open()
  printWindow.document.write(html)
  printWindow.document.close()
}

function headingLevel(level: number) {
  return [HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3,
    HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6][level - 1]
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
