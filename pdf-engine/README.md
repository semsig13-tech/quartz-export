# TDOC PDF engine

Static browser-side DOCX → PDF converter based on [libreoffice-wasm](https://github.com/eze-paz/libreoffice-wasm), pinned to v0.2.0.

The TDOC-copy preview deployment downloads the upstream engine sources and compressed LibreOffice runtime assets, expands them into the Quartz Pages artifact, and publishes this directory at:

`https://semsig13-tech.github.io/TDOC-copy/pdf-engine/`

This is a test host. Once conversion is validated, the engine can be moved to a dedicated `tdoc-pdf-engine` repository and the plugin URL updated.

The DOCX is transferred from the TDOC page to a same-origin iframe and converted locally in the browser. No document is uploaded to a server.

Requirements: Chromium 137+ with WebAssembly JSPI. First use downloads the LibreOffice runtime (roughly 80 MB compressed); browser caching is used on subsequent conversions.

The upstream JavaScript glue is MIT licensed. LibreOffice binaries are distributed under MPL-2.0 and third-party notices supplied by the upstream project.
