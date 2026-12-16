export interface ExportDocument {
  slug: string
  title: string
  /** Label shown in the site Explorer, including source-filename fallback. */
  displayName?: string
  /** Original source folder labels used by the custom Explorer trie. */
  folderNames?: string[]
  folder: string
  markdown: string
  /** Site-relative URL, including the Quartz baseUrl prefix. */
  url: string
  isIndex?: boolean
  isDraft?: boolean
  noteOrder?: number
  folderOrder?: number
}

export interface ExportManifest {
  version: 1
  generatedAt: string
  siteBaseUrl: string
  documents: ExportDocument[]
}

export interface TdocExportOptions {
  manifestPath?: string
  iconPath?: string
  iconPathLight?: string
  iconPathDark?: string
  toolbarSelector?: string
  explorerSelector?: string
  includeDrafts?: boolean
  buttonLabel?: string
  customCss?: string
  themeXml?: string
  /** Enable PDF export in the browser dialog. Defaults to true. */
  enablePdfExport?: boolean
  /** Enable DOCX export in the browser dialog. Defaults to true. */
  enableDocxExport?: boolean
  /** Public output path for the header image copied from the plugin's static folder. */
  headerImagePath?: string
}
