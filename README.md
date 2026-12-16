# SharePoint Bulk Downloader

A browser extension for **Chrome** and **Firefox** that downloads hundreds of files from a SharePoint folder automatically — one by one, directly to a local folder, with no "Save As" dialog per file.

Built to solve the problem of downloading large SharePoint folders (96 GB+, 600+ files) where downloading everything at once causes crashes, but clicking each file manually would take hours.

---

## Features

- **No "Save As" dialogs** — Uses the File System Access API: you pick a destination folder once, files stream directly to disk.
- **Sequential downloads** — One file at a time, preventing the browser crash that bulk downloads cause.
- **Live statistics** — Current speed, ETA, elapsed time, bytes downloaded, average speed, file count.
- **Per-file progress** — Byte-level progress bar for each file while it downloads.
- **Completed files list** — Full log of every downloaded file with status (✓ ok / ✗ failed / – skipped) and timestamp.
- **Activity log** — Color-coded, timestamped log of every event. Exportable as `.txt`.
- **Retry failed files** — Re-queue only failed files without re-downloading successful ones.
- **Skip existing** — Resume interrupted sessions without re-downloading files already on disk.
- **Transcripts only** — Downloads the transcripts of every recording in the folder as `.vtt` and/or `.txt`, without downloading the videos.
- **Choose what to download** — Filter and check individual files before starting, in both modes.
- **Recursive subfolders** — Optionally mirrors the full folder hierarchy.
- **Shared folders** — Works with SharePoint folders shared with you by others.

---

## Requirements

| Browser | Minimum version |
|---------|----------------|
| Chrome / Edge | 86+ |
| Brave | only with `brave://flags/#file-system-access-api` set to **Enabled** (off by default) |
| Firefox | not supported |

> The File System Access API (`showDirectoryPicker`) is required. Without it, **Escolher pasta...** fails with `window.showDirectoryPicker is not a function`.

---

## Installation

### Chrome / Edge

1. Download or clone this repository.
2. Generate the icons (see [Icons](#icons) below).
3. Open `chrome://extensions`.
4. Enable **Developer mode** (top right toggle).
5. Click **Load unpacked** and select the `sharepoint-downloader` folder.

### Firefox

1. Open `about:debugging#/runtime/this-firefox`.
2. Click **Load Temporary Add-on**.
3. Select the `manifest.json` file inside the `sharepoint-downloader` folder.

> **Note:** Temporary add-ons in Firefox are removed on browser restart. For a persistent install, the extension must be signed via [AMO](https://addons.mozilla.org/).

---

## Icons

The repository does not include binary PNG icons. To generate them:

1. Open `generate_icons.html` in any browser (double-click the file).
2. Click **Gerar e Baixar Ícones** — three PNG files download automatically.
3. Move `icon16.png`, `icon48.png`, and `icon128.png` into the `icons/` folder.

---

## Usage

1. Navigate to the SharePoint folder you want to download.
2. Click the extension icon in the browser toolbar — a new tab opens.
3. The extension auto-detects the SharePoint tab and folder path.
4. Click **Escolher pasta...** to select your local destination folder (done once per session).
5. Optionally set a subfolder name and configure options.
6. Click **Listar Arquivos** — the extension calls the SharePoint REST API to enumerate all files.
7. Uncheck what you do not want. Use the filter plus **Marcar todos** / **Desmarcar todos** to select by name or folder (both act on every match, including the ones beyond the 500 shown).
8. Click **Iniciar Downloads**.

Files stream directly to your chosen folder. Keep the tab open while downloads run.

### Transcripts only

1. Under **O que baixar**, select **Somente transcrições (gravações)** and choose `.vtt`, `.txt` or both.
2. Click **Listar Arquivos**, then **Iniciar Downloads**. Keep the SharePoint tab open: the transcripts are fetched through it.

Output keeps the folder structure and the recording name:

| Case | Output |
|------|--------|
| `Reunião.mp4` | `Reunião.vtt`, `Reunião.txt` |
| More than one transcript | Main one as above, others with the language: `Reunião.en-US.vtt` |
| `Reunião.mp4` and `Reunião.mov` in the same folder | `Reunião.mp4.vtt`, `Reunião.mov.vtt` |

`_relatorio-transcricoes.csv` is saved in the destination subfolder with the status of each recording: `Baixada`, `Já existia`, `Sem transcrição`, `Falha`, `Não processada` (cancelled before reaching it) or `Não selecionada`. It covers the last listing only and replaces the previous report.

Only transcripts that already exist are downloaded. The extension does not transcribe videos.

### Tabs

| Tab | Description |
|-----|-------------|
| **Fila** | Files scanned and waiting to download |
| **Concluídos** | Files already downloaded, with status and timestamp |
| **Log** | Full activity log, exportable as `.txt` |

### Controls

| Button | Action |
|--------|--------|
| **Pausar** | Finishes the current file, then pauses |
| **Continuar** | Resumes from where it paused |
| **Cancelar** | Stops. A file being downloaded is aborted and is not considered done; a transcript in progress is finished first (a few seconds) |
| **Tentar novamente** | Re-queues only failed files |
| **Exportar .txt** | Saves the full session log to a text file |

---

## How it works

### File listing

The extension uses the SharePoint REST API with your existing browser session (no separate authentication needed):

```
GET  /_api/web/lists?$expand=RootFolder                          # finds the library that contains the folder
POST /_api/contextinfo                                            # form digest for the POST below (cached, auto-renewed)
POST /_api/web/lists(guid'{id}')/RenderListDataAsStream           # files + subfolders of one folder, paged
```

`RenderListDataAsStream` is the same endpoint the SharePoint UI uses to open a folder. Each request is ordered by `ID` (an indexed column) and returns at most 4,000 rows, following `NextHref` until the last page. This keeps every query under SharePoint Online's **List View Threshold (5,000 items)**, so folders with tens of thousands of files list correctly.

Subfolders are walked recursively, one folder at a time. A subfolder that fails to list is logged and skipped; a failure on the selected (root) folder stops the scan and is shown on screen.

### Transcripts

```
GET /_api/v2.1/drives/{driveId}/items/{UniqueId}/media/transcripts                       # transcripts of one recording
GET /_api/v2.1/drives/{driveId}/items/{UniqueId}/media/transcripts/{id}/content?format=json
```

`driveId` is `b!` + base64url of the site, web and library GUIDs. The JSON is converted locally to `.vtt` and `.txt` (`transcripts.js`).

> We found no Microsoft documentation for this endpoint; it is the resource the SharePoint video player uses. It may change without notice.

An empty list means the recording has no transcript. Any HTTP error is reported as a failure, never as "no transcript".

### File download

Each file is fetched via `fetch()` with `credentials: 'include'` (uses your browser session cookies), then written to disk using the [File System Access API](https://developer.mozilla.org/en-US/docs/Web/API/File_System_API):

```
response.body  →  TransformStream (progress tracking)  →  FileSystemWritableFileStream (disk)
```

This pipeline streams data directly without buffering the entire file in memory — safe even for very large files.

### Speed calculation

Speed is computed as a 5-second rolling average over the bytes received from the network stream, updated every 500 ms.

---

## Troubleshooting

### "Pasta não detectada"

The extension could not read the current folder path from the URL. Use the **Caminho manual** field: paste the SharePoint folder URL or the server-relative path (`/sites/SiteName/Library/Folder`).

### Files not listing (403 / empty result)

- Make sure you are authenticated to SharePoint in the same browser session.
- For shared folders from another tenant, navigate directly to the shared link first, then open the extension.
- Check the **Log** tab for the exact API error.

### "SPQueryThrottledException" / "excede o limite do modo de exibição de lista"

Fixed in 2.0.1. Versions up to 2.0.0 listed folders with `GetFolderByServerRelativeUrl(...)/Files`, which SharePoint blocks when a folder has more than 5,000 items. Reload the extension to get the new listing method.

### "O SharePoint limitou temporariamente as requisições" / `Throttle.htm`

SharePoint Online limits requests per account. API calls are spaced by 1 second to avoid it. If the limit is hit anyway, the queue pauses: it resumes by itself when SharePoint sends `Retry-After`; otherwise wait a few minutes, check that the folder opens normally in the browser, and click **Continuar**. Do not keep reloading: calls made while throttled still count toward the limit.

### Downloads stop after browser sleeps

Chrome and Firefox may suspend tabs when the system sleeps. Keep the machine awake during large downloads, or use your OS's power settings to prevent sleep.

---

## Project structure

```
sharepoint-downloader/
├── manifest.json          # Extension manifest (Manifest V3)
├── background.js          # Service worker — opens the app tab on icon click
├── content.js             # Content script — SharePoint REST API calls
├── app.html               # Main UI (full-page tab)
├── app.js                 # UI logic, download engine, speed tracking, log
├── app.css                # Styles
├── throttle.js            # Detects SharePoint throttling (shared by app and content script)
├── transcripts.js         # Transcript conversion and output names (pure functions)
├── tests/                 # Automated tests (node --test)
├── generate_icons.html    # Utility to generate icon PNG files
├── icons/                 # Extension icons (user-generated, not tracked)
├── CHANGELOG.md
├── LICENSE
└── README.md
```

---

## Tests

```
node --test
```

Requires Node.js 20+. No dependencies to install.

---

## Contributing

Pull requests are welcome. For significant changes, please open an issue first to discuss what you'd like to change.

---

## License

[MIT](LICENSE)
