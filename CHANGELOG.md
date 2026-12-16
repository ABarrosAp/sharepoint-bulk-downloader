# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [2.1.0] - 2026-12-16

### Added
- **Modo "Somente transcrições (gravações)"**: baixa as transcrições de todas as gravações da pasta e das subpastas em `.vtt` e/ou `.txt`, sem baixar os vídeos. Gera `_relatorio-transcricoes.csv` com a situação de cada gravação.
- **Seleção do que baixar**: depois de listar, cada item pode ser marcado ou desmarcado, com filtro por nome ou pasta. Vale para os dois modos.
- `transcripts.js`: conversão das transcrições e nomes dos arquivos de saída.
- Testes automáticos em `tests/` (`node --test`).
- **Limite de requisições do SharePoint** (`429`, `503` ou `Throttle.htm`): as chamadas à API são espaçadas em 1 segundo. Se o limite for atingido, a fila pausa em vez de insistir, e retoma sozinha quando o SharePoint informa o tempo de espera.

### Fixed
- **Cancelar**: a tela terminava em "Concluído", contando como baixados os itens não processados. Agora mostra "Cancelado" e quantos ficaram de fora. O arquivo em download é interrompido na hora, em vez de seguir até o fim.
- Arquivo vazio deixado por um download interrompido não é mais pulado por "Pular arquivos já existentes".
- O tempo em pausa não entra mais no tempo decorrido, na velocidade média nem na estimativa.
- **"Escolher pasta..." no Brave**: o clique mostrava `window.showDirectoryPicker is not a function`, porque o Brave desliga a File System Access API por padrão. Agora a tela explica como ativar (`brave://flags/#file-system-access-api`) ou indica usar Chrome/Edge.

### Changed
- A versão mostrada na tela agora vem do `manifest.json`.
- README: o Firefox foi removido dos navegadores suportados (não tem `showDirectoryPicker`) e o Brave foi incluído com a observação do flag.

## [2.0.1] - 2026-09-28

### Fixed
- **Folders with more than 5,000 items**: listing failed with `Erro 500` / `SPQueryThrottledException` ("excede o limite do modo de exibição de lista"). Listing now uses `RenderListDataAsStream` ordered by `ID` and paged by `NextHref` (4,000 rows per page), which stays under SharePoint Online's List View Threshold.
- Subfolder listing is no longer capped at 1,000 subfolders per folder: files and subfolders now come from the same paged request.

### Changed
- `content.js`: `buildFolderApiUrl` and `fetchAllPages` replaced by `spFetchJson`, `createDigestProvider`, `findLibraryForFolder` and `listFolderChildren`.

## [2.0.0] - 2025-06-24

### Changed
- **Architecture**: Replaced popup with a full-page browser tab (`app.html`), required for long-running downloads and File System Access API usage.
- **Download engine**: Replaced `chrome.downloads` API with the **File System Access API** (`showDirectoryPicker` + `FileSystemDirectoryHandle`). Files are now streamed directly to disk via `ReadableStream.pipeTo()` — eliminating all "Save As" dialogs.

### Added
- **Speed indicator**: Rolling 5-second window speed calculation updated every 500 ms.
- **Statistics grid**: Live display of current speed, ETA, elapsed time, bytes downloaded, file count, and average speed.
- **Per-file progress bar**: Byte-level progress for each individual file during download.
- **Completed files tab**: Full list of downloaded files with status icons (✓ ok / ✗ failed / – skipped), file size, and timestamp.
- **Activity log tab**: Dark-themed, color-coded log (INFO / SUCCESS / WARN / ERROR) with timestamps. Includes "Export .txt" button to save the full session log.
- **Retry failed**: Button to re-queue and retry only the files that failed, without re-downloading successful ones.
- **Skip existing files**: Option to skip files that already exist in the destination folder (useful for resuming interrupted sessions).

### Fixed
- API calls now use the correct SharePoint site collection URL (`_api/web` relative to `/sites/SiteName`) instead of the root origin, fixing empty results for shared folders.
- Improved SharePoint URL detection to handle more patterns including `_layouts/15/onedrive.aspx` and direct folder paths.

## [1.0.0] - 2025-06-24

### Added
- Initial release: browser extension for Chrome and Firefox (Manifest V3).
- SharePoint REST API integration to list folder contents recursively.
- Sequential downloads via `chrome.downloads` API.
- Pause, resume, and cancel controls.
- Persistent download queue via `chrome.storage.local` (survives service worker restarts).
- Automatic SharePoint folder path detection from URL parameters.
- Manual path override for cases where auto-detection fails.
- Diagnostic panel showing detected site URL and folder path.
