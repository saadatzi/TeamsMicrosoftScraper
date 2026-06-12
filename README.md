# Teams Chat Exporter

Exports Microsoft Teams chat conversations into a structured, standalone HTML file that visually resembles the Teams UI and a machine-friendly JSON export.

This repository contains a Playwright-based tool that automates Teams Web, scrolls the full chat history (handles Teams' lazy-loading), extracts rich message content (mentions, links, emojis), and writes the output in a memory-friendly, resumable way.

Key features

- Headed Playwright (Chromium) automation for manual login and session persistence.
- Disk-backed export with incremental chunking to avoid RAM exhaustion for very long chats.
- Resume support: interrupted exports can be resumed from the saved temp folder.
- Robust lazy-loading handling: repeated upward scrolls with polling and heuristics to detect when no more messages are available.
- Rich content preservation and sanitization: emojis, mentions and links are preserved; Teams-only widgets are removed and emoji markup is converted to plain emoji/alt text.
- Deduplication and ordering: messages are deduplicated using message IDs or deterministic signatures and finally ordered by timestamp (when available).
- Outputs both a single self-contained HTML file (inline CSS) and a JSON file with the raw message objects.

Prerequisites

- Node.js 18+ (npm)
- Internet access and a Microsoft account with access to the target Teams chat

Installation

```bash
# 1. Install npm dependencies
npm install

# 2. Install Playwright browsers (Chromium only required for this script)
npx playwright install chromium
```

Usage

1. Edit the `CONFIG` object at the top of `export-teams-chat.js` to set the target chat and output name (optional). Example keys you may want to change:

```javascript
const CONFIG = {
  chatName: "Testsession of job 72 and DCGW handover invoice through CollectionAPI",
  outputHtmlName: "Testsession of job 72 and DCGW handover invoice through CollectionAPI",
  // resume and temp behavior
  enableResume: true,
  cleanupTempAfterSuccess: false,
  // scrolling and performance tuning
  scrollDelayMs: 800,
  scrollUpDistance: 600,
  maxScrolls: 200,
  stabilizationThreshold: 3,
  topStabilizationThreshold: 10,
  extraLoadPollMs: 500,
  extraLoadTimeoutMs: 6000,
};
```

2. Run the exporter:

```bash
node export-teams-chat.js
```

3. A Chromium window will open and navigate to `https://teams.microsoft.com/v2/`.
   - If you are not logged in, sign in manually in this window.
   - When you see the Teams UI, switch to your terminal and press Enter.

4. The script will navigate to the Chat section, open the configured chat, and start scrolling to load history. Progress and diagnostics are logged to the terminal.

What the script writes

- Final outputs (written to the repository root):
  - `<outputHtmlName>.html` — a single self-contained HTML file with inline CSS that visually resembles Teams chat
  - `<outputHtmlName>.json` — the raw array of message objects in chronological order

- Temp / resume data (directory):
  - `.teams-export-temp/<sanitized-chat-name>/` — created during export and used to persist chunks and resume metadata. Contains:
    - `chunk-00001.json`, `chunk-00002.json`, ... — incremental message chunks written during export
    - `session-manifest.json` — metadata about the export run
    - `seen-keys.txt` — list of message keys already encountered (for deduplication)
    - `teams-debug-context.json` — a lightweight snapshot of DOM context useful for debugging selector issues

- Browser session data (to preserve login):
  - `.teams-browser-data/` — Playwright user-data dir (created on first run) that stores cookies/localStorage so you don't have to sign in every run. Delete this folder to force a fresh login.

Message JSON format

Each message in the JSON array has the shape:

```json
{
  "author": "Author Name",
  "timestamp": "2026-06-12T09:32:44.476Z", // ISO when available, otherwise best-effort string
  "contentHtml": "<div>...sanitized message HTML...</div>",
  "id": "optional-message-id-if-available"
}
```

The HTML export uses `contentHtml` directly so mentions, links and emoji render in the saved file.

How resume works

- If `.teams-export-temp/<sanitized-chat-name>/` exists and `enableResume` is true, the script will:
  - Load `seen-keys.txt` and the manifest to know which messages have already been persisted
  - Continue scrolling and writing new chunk files for any newly discovered messages
  - Avoid re-writing duplicate messages

- To force a fresh export, delete the temp folder for that chat:

```bash
rm -rf .teams-export-temp/<sanitized-chat-name>
```

Tuning and troubleshooting

If the exporter stops early or misses messages, try the following:

- Increase `extraLoadTimeoutMs` (e.g. 15000) and `scrollDelayMs` to give Teams more time to fetch older messages.
- Reduce `scrollUpDistance` to 400–600 to make loading more incremental for very deep history.
- Increase `maxScrolls` if your chat is extremely long (but be mindful of run time).
- Watch the terminal logs. Useful log messages include:
  - "Detected Teams UI – login successful." — the UI was found after you pressed Enter
  - "Using message context: url=... candidates=..." — which DOM context/frame the script is using
  - "Scroll N: X visible, Y unique total (new: Z, top A -> B)" — progress while scrolling
  - "late load detected after ...ms" — indicates Teams delayed appending older messages after a scroll

Selector / tenant differences

- Teams DOM can vary across tenants and Teams app versions. If the extractor finds 0 messages or misses message content:
  - Open DevTools in the Chromium instance the script launched and inspect a single message row.
  - Copy a CSS selector for a message top-level element and update `extractMessagesFromDom()` selectors in `export-teams-chat.js`.
  - Use the `teams-debug-context.json` file written to the temp folder to see the script's candidate selectors and context.

Memory / performance

- Large exports previously exhausted RAM. The exporter now writes incremental chunks to disk after each scroll pass and streams the final HTML/JSON from the chunks, preventing large memory usage.
- If you see `MaxListenersExceededWarning`, update to the latest script (this repo fixes the common cause). If it still appears, you can increase Node's limit temporarily:

```bash
node --max-http-header-size=16384 export-teams-chat.js
```

(However the preferred approach is to use the latest script which manages listeners correctly.)

Debugging and artifacts

- Intermediate debug files are written to the temp folder. If you need to troubleshoot selector or ordering issues, attach the `teams-debug-context.json` and a few `chunk-*.json` files when asking for help.

Limitations and known issues

- Resume replays the DOM scraping from the top; it does not restore the browser's scroll position. Resume deduplicates messages by comparing message keys, so re-scraped duplicates are skipped.
- Extremely slow tenant responses may still require increasing `extraLoadTimeoutMs` and `scrollDelayMs`.
- The extractor uses heuristics. If your tenant's Teams DOM deviates significantly, a one-line selector tweak in `export-teams-chat.js` may be required.

Development notes (for maintainers)

- Main script: `export-teams-chat.js` — all logic is contained in this file and it's annotated with comments explaining scrolling, extraction and persistence.
- Temp dir: `.teams-export-temp/<sanitized-chat-name>/` — chunking and manifest files live here.
- To start fresh for one chat remove its temp dir and the `.teams-browser-data` folder.

Project structure

```
├── package.json
├── export-teams-chat.js
├── README.md
├── .teams-browser-data/            # Playwright user-data dir (stores login/session)
├── .teams-export-temp/            # temp + resume data (created during export)
├── <output>.html                  # generated HTML export
└── <output>.json                  # generated JSON export
```
