import fs from "node:fs/promises"
import path from "node:path"
import { fileURLToPath } from "node:url"
import type { QuartzEmitterPlugin } from "@quartz-community/types"
import type { TdocExportOptions, ExportManifest, ExportDocument } from "./types.js"

const DEFAULTS: Required<TdocExportOptions> = {
  manifestPath: "static/tdoc-export-index.json",
  iconPath: "static/tdoc-export.svg",
  iconPathLight: "static/tdoc-export-light.svg",
  iconPathDark: "static/tdoc-export-dark.svg",
  toolbarSelector: ".search, .darkmode, .readermode",
  explorerSelector: ".explorer",
  includeDrafts: false,
  buttonLabel: "Экспорт",
  customCss: "static/export.css",
  themeXml: "themes/export-theme.xml",
  headerImagePath: "static/header-image.png",
  enablePdfExport: true,
  enableDocxExport: true,
}

function safeAssetPath(value: string, fallback: string): string {
  const normalized = value.replace(/\\/g, "/").replace(/^\/+/, "")
  if (!normalized || normalized.split("/").some((part) => part === "." || part === "..")) return fallback
  return normalized
}

function sitePath(baseUrl: string, relativePath: string): string {
  const prefix = baseUrl.split("/").filter(Boolean).slice(1).join("/")
  return "/" + [prefix, relativePath.replace(/^\/+/, "")].filter(Boolean).join("/")
}

function makeClientConfig(baseUrl: string, options: {
  manifestPath: string
  iconPath: string
  iconPathLight: string
  iconPathDark: string
  toolbarSelector: string
  explorerSelector: string
  buttonLabel: string
  customCss: string
  themeXml: string
  mathCss: string
  headerImagePath: string
  enablePdfExport: boolean
  enableDocxExport: boolean
}) {
  return {
    manifestPath: sitePath(baseUrl, options.manifestPath),
    iconPath: sitePath(baseUrl, options.iconPath),
    iconPathLight: sitePath(baseUrl, options.iconPathLight),
    iconPathDark: sitePath(baseUrl, options.iconPathDark),
    toolbarSelector: options.toolbarSelector,
    explorerSelector: options.explorerSelector,
    buttonLabel: options.buttonLabel,
    customCss: options.customCss ? sitePath(baseUrl, options.customCss) : "",
    themeXml: options.themeXml ? sitePath(baseUrl, options.themeXml) : "",
    headerImagePath: sitePath(baseUrl, options.headerImagePath),
    enablePdfExport: options.enablePdfExport,
    enableDocxExport: options.enableDocxExport,
    mathCss: sitePath(baseUrl, "static/katex/katex.min.css"),
  }
}

async function collectFiles(directory: string, outputFiles: string[]): Promise<void> {
  for (const entry of await fs.readdir(directory, { withFileTypes: true })) {
    const target = path.join(directory, entry.name)
    if (entry.isDirectory()) await collectFiles(target, outputFiles)
    else outputFiles.push(target)
  }
}

export const TdocExport: QuartzEmitterPlugin<TdocExportOptions> = (userOptions = {}) => {
  const options = { ...DEFAULTS, ...userOptions }
  const manifestPath = safeAssetPath(options.manifestPath, DEFAULTS.manifestPath)
  const iconPath = safeAssetPath(options.iconPath, DEFAULTS.iconPath)
  const iconPathLight = safeAssetPath(options.iconPathLight, DEFAULTS.iconPathLight)
  const iconPathDark = safeAssetPath(options.iconPathDark, DEFAULTS.iconPathDark)
  const cssPath = options.customCss ? safeAssetPath(options.customCss, DEFAULTS.customCss) : ""
  const themePath = options.themeXml ? safeAssetPath(options.themeXml, DEFAULTS.themeXml) : ""
  const headerImagePath = safeAssetPath(options.headerImagePath ?? DEFAULTS.headerImagePath, DEFAULTS.headerImagePath)

  return {
    name: "TdocExport",
    async emit(ctx, content) {
      const baseUrl = String(ctx.cfg.configuration.baseUrl ?? "")
      // Quartz may append virtual pages (plain objects) to the processed
      // Markdown tuples before calling emitters. Only real VFile tuples can be
      // exported; virtual pages do not contain a source Markdown file.
      const documents: ExportDocument[] = (content as unknown[]).flatMap((entry) => {
        if (!Array.isArray(entry) || entry.length < 2) return []
        const file = entry[1] as { data?: Record<string, any>; value?: unknown; filePath?: string } | undefined
        if (!file || typeof file !== "object") return []

        const data = file.data ?? {}
        const slug = String(data.slug ?? data.relativePath ?? "").replace(/^\/+|\/+$/g, "")
        if (!slug || slug.split("/").some((segment) => segment === "tags")) return []

        const frontmatter = data.frontmatter ?? {}
        const isIndex = path.posix.basename(slug).toLowerCase() === "index"
        const isDraft = frontmatter.draft === true
        if (!options.includeDrafts && isDraft && !isIndex) return []

        const title = String(frontmatter.title ?? data.title ?? path.posix.basename(slug))
        const folder = path.posix.dirname(slug) === "." ? "" : path.posix.dirname(slug)
        // Match custom-explorer's displayName fallback: when the page title is
        // "index", show the original source filename rather than the slugified
        // segment. For folder index.md, the folder segment is its display name.
        const sourcePath = String(file.filePath ?? data.filePath ?? slug).replace(/\\/g, "/")
        const sourceSegments = sourcePath.split("/").filter(Boolean)
        const contentSegment = sourceSegments.lastIndexOf("content")
        const relativeSourceSegments = contentSegment >= 0
          ? sourceSegments.slice(contentSegment + 1)
          : sourceSegments.slice(-Math.max(1, slug.split("/").length))
        const folderNames = relativeSourceSegments.slice(0, -1)
        const displayName = title === "index"
          ? path.posix.basename(isIndex ? folder || slug : slug)
          : title
        const rawMarkdown = typeof file.value === "string" ? file.value : String(file.value ?? "")
        const markdown = isDraft && isIndex && !options.includeDrafts ? "" : rawMarkdown.replace(/^\uFEFF?---\s*\r?\n[\s\S]*?\r?\n---\s*\r?\n/, "")
        const noteOrder = typeof frontmatter.noteOrder === "number" ? frontmatter.noteOrder : undefined
        const folderOrder = typeof frontmatter.folderOrder === "number" ? frontmatter.folderOrder : undefined
        // Quartz routes index.md to its containing folder, not /folder/index.
        const routeSlug = isIndex ? folder : slug
        return [{ slug, title, displayName, folderNames, folder, markdown, url: sitePath(baseUrl, routeSlug), isIndex, isDraft, noteOrder, folderOrder }]
      }).sort((a, b) => a.slug.localeCompare(b.slug, "ru"))

      const manifest: ExportManifest = {
        version: 1,
        generatedAt: new Date().toISOString(),
        siteBaseUrl: baseUrl,
        documents,
      }
      const outputRoot = ctx.argv.output
      const outputFiles: string[] = []
      const pluginRoot = path.dirname(fileURLToPath(import.meta.url))

      const writeAsset = async (relativePath: string, data: string | Buffer) => {
        const target = path.join(outputRoot, relativePath)
        await fs.mkdir(path.dirname(target), { recursive: true })
        await fs.writeFile(target, data)
        outputFiles.push(target)
      }
      const copyAsset = async (source: string, relativePath: string) => {
        const target = path.join(outputRoot, relativePath)
        await fs.mkdir(path.dirname(target), { recursive: true })
        await fs.copyFile(source, target)
        outputFiles.push(target)
      }

      await writeAsset(manifestPath, JSON.stringify(manifest))
      await copyAsset(path.join(pluginRoot, "../static/icon.svg"), iconPath)
      await copyAsset(path.join(pluginRoot, "../static/icon-light.svg"), iconPathLight)
      await copyAsset(path.join(pluginRoot, "../static/icon-dark.svg"), iconPathDark)
      if (cssPath) await copyAsset(path.join(pluginRoot, "../static/export.css"), cssPath)
      if (themePath) await copyAsset(path.join(pluginRoot, "../themes/export-theme.xml"), themePath)
      await copyAsset(path.join(pluginRoot, "..", headerImagePath), headerImagePath)
      // Publish attachments from the active Quartz content directory and the
      // common alternative docs directory. Copy each file explicitly so the
      // output path is always public/media/... rather than public/content/media/...
      const copiedMedia = new Set<string>()
      for (const contentDirectory of ["content", "docs"]) {
        for (const directory of ["media", "Media"]) {
          const mediaSource = path.join(process.cwd(), contentDirectory, directory)
          try {
            await fs.access(mediaSource)
            const mediaFiles: string[] = []
            await collectFiles(mediaSource, mediaFiles)
            for (const sourceFile of mediaFiles) {
              const relativePath = path.relative(path.join(process.cwd(), contentDirectory), sourceFile)
                .split(path.sep).join("/")
              if (copiedMedia.has(relativePath)) continue
              copiedMedia.add(relativePath)
              await copyAsset(sourceFile, relativePath)
            }
          } catch {
            // Continue: the other content root or media casing may exist.
          }
        }
      }

      await copyAsset(path.join(pluginRoot, "../node_modules/katex/dist/katex.min.css"), "static/katex/katex.min.css")
      const fontOutput = path.join(outputRoot, "static/katex/fonts")
      await fs.cp(path.join(pluginRoot, "../node_modules/katex/dist/fonts"), fontOutput, { recursive: true })
      outputFiles.push(path.join(outputRoot, "static/katex/katex.min.css"))
      const collectFontFiles = async (directory: string): Promise<void> => {
        for (const entry of await fs.readdir(directory, { withFileTypes: true })) {
          const target = path.join(directory, entry.name)
          if (entry.isDirectory()) await collectFontFiles(target)
          else outputFiles.push(target)
        }
      }
      await collectFontFiles(fontOutput)

      // Publish a self-contained browser script with the site-specific settings prepended.
      const clientBundle = await fs.readFile(path.join(pluginRoot, "client.js"), "utf8")
      const clientConfig = makeClientConfig(baseUrl, {
        manifestPath, iconPath, iconPathLight, iconPathDark, toolbarSelector: options.toolbarSelector,
        explorerSelector: options.explorerSelector, buttonLabel: options.buttonLabel,
        customCss: cssPath, themeXml: themePath, mathCss: "static/katex/katex.min.css", headerImagePath,
        enablePdfExport: options.enablePdfExport, enableDocxExport: options.enableDocxExport,
      })
      await writeAsset("static/tdoc-export.js", `window.__TDOC_EXPORT_CONFIG__=${JSON.stringify(clientConfig)};\n${clientBundle}`)
      return outputFiles as any
    },

    getQuartzComponents() {
      return []
    },

    externalResources(ctx) {
      const baseUrl = String(ctx.cfg.configuration.baseUrl ?? "")
      return {
        js: [{
          loadTime: "afterDOMReady",
          contentType: "external",
          moduleType: "module",
          src: sitePath(baseUrl, "static/tdoc-export.js"),
        }],
      }
    },
  }
}

export default TdocExport
