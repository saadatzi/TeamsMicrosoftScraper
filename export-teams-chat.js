/**
 * Teams Chat Exporter
 *
 * Uses Playwright to automate Microsoft Teams web, navigate to a specific chat,
 * scroll through all messages, extract them from the DOM, and generate a
 * standalone HTML file that visually resembles the Teams UI.
 *
 * Usage:
 *   npm install
 *   node export-teams-chat.js
 *
 * The script will:
 *   1. Launch Chromium (non-headless so you can login manually).
 *   2. Save/load a persistent browser context so you only log in once.
 *   3. Navigate to the Chat section and open the target chat.
 *   4. Scroll to the bottom and then continuously scroll up to load the
 *      entire message history.
 *   5. Extract every message (author, timestamp, rich content) from the DOM.
 *   6. Write the HTML and a companion JSON file.
 */

const { chromium } = require("playwright");
const crypto = require("crypto");
const fs = require("fs");
const path = require("path");

// ──────────────────────────────────────────────
// Configuration – tweak these values as needed
// ──────────────────────────────────────────────
const CONFIG = {
  // The exact chat name shown in the Teams chat list.
  chatName: "Team Zenith - Sprint planning",

  // Output filenames (HTML and companion JSON).
  outputHtmlName: "Team Zenith - Sprint planning",

  // Browser context directory for session persistence.
  userDataDir: path.join(__dirname, ".Team Zenith - Sprint planning"),

  // Scroll timing – increase if your connection is slow.
  scrollDelayMs: 800, // pause between scrolls
  scrollUpDistance: 600, // pixels to scroll up each iteration
  maxScrolls: 5000, // high safety cap for very long chats
  stabilizationThreshold: 6, // no-new-message scrolls before considering stop
  topStabilizationThreshold: 3, // repeated top/no-movement detections before stop
  extraLoadPollMs: 1000, // extra polling interval when Teams is still loading older history
  extraLoadTimeoutMs: 6000, // max extra wait after a no-progress scroll
  enableResume: true, // reuse temp chunks/index if a previous export was interrupted
  cleanupTempAfterSuccess: false, // keep temp chunks so a later run can resume/incrementally extend
  pageLoadTimeoutMs: 30_000,
};

// ──────────────────────────────────────────────
// Logging helpers
// ──────────────────────────────────────────────
function log(...args) {
  console.log(`[${new Date().toISOString()}]`, ...args);
}

function ensureHtmlFileName(fileName) {
  return /\.html?$/i.test(fileName) ? fileName : `${fileName}.html`;
}

function buildOutputPaths() {
  const htmlName = ensureHtmlFileName(CONFIG.outputHtmlName);
  const htmlPath = path.join(__dirname, htmlName);
  const jsonPath = htmlPath.replace(/\.html?$/i, ".json");
  return { htmlPath, jsonPath };
}

function sanitizeFileComponent(text) {
  return (text || "export")
    .replace(/[<>:"/\\|?*]+/g, "-")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 80);
}

function createExportSession() {
  const tempRoot = path.join(__dirname, ".teams-export-temp");
  const tempDir = path.join(tempRoot, sanitizeFileComponent(CONFIG.chatName));
  const manifestPath = path.join(tempDir, "session-manifest.json");
  const seenKeysPath = path.join(tempDir, "seen-keys.txt");

  fs.mkdirSync(tempDir, { recursive: true });

  const session = {
    tempDir,
    manifestPath,
    seenKeysPath,
    chunkFiles: [],
    seenKeys: new Set(),
    totalUniqueMessages: 0,
    nextChunkIndex: 0,
    resumed: false,
  };

  if (!CONFIG.enableResume) {
    return session;
  }

  try {
    let manifest = null;
    if (fs.existsSync(manifestPath)) {
      manifest = JSON.parse(fs.readFileSync(manifestPath, "utf-8"));
    }

    const chunkFiles = [];
    const existingChunkNames = fs
      .readdirSync(tempDir, { withFileTypes: true })
      .filter(
        (entry) => entry.isFile() && /^chunk-\d+\.json$/i.test(entry.name),
      )
      .map((entry) => entry.name)
      .sort();

    for (const fileName of existingChunkNames) {
      const match = fileName.match(/^chunk-(\d+)\.json$/i);
      const passIndex = match ? Number(match[1]) : chunkFiles.length;
      const filePath = path.join(tempDir, fileName);
      let count = 0;
      try {
        const parsed = JSON.parse(fs.readFileSync(filePath, "utf-8"));
        count = Array.isArray(parsed) ? parsed.length : 0;
      } catch {
        count = 0;
      }
      chunkFiles.push({ passIndex, path: filePath, count });
    }

    if (fs.existsSync(seenKeysPath)) {
      const lines = fs
        .readFileSync(seenKeysPath, "utf-8")
        .split(/\r?\n/)
        .map((line) => line.trim())
        .filter(Boolean);
      session.seenKeys = new Set(lines);
    }

    if (session.seenKeys.size === 0 && chunkFiles.length > 0) {
      for (const chunkFile of chunkFiles) {
        try {
          const messages = JSON.parse(fs.readFileSync(chunkFile.path, "utf-8"));
          for (const message of messages || []) {
            session.seenKeys.add(buildMessageIdentity(message));
          }
        } catch {
          // ignore broken chunk during reconstruction
        }
      }
      fs.writeFileSync(
        seenKeysPath,
        `${Array.from(session.seenKeys).join("\n")}${session.seenKeys.size ? "\n" : ""}`,
        "utf-8",
      );
    }

    session.chunkFiles = chunkFiles;
    session.totalUniqueMessages =
      manifest?.totalUniqueMessages ||
      chunkFiles.reduce((sum, chunk) => sum + (chunk.count || 0), 0);
    session.nextChunkIndex =
      chunkFiles.reduce((max, chunk) => Math.max(max, chunk.passIndex), -1) + 1;
    session.resumed = chunkFiles.length > 0 || session.seenKeys.size > 0;
    saveExportSessionManifest(session);
  } catch {
    // If resume reconstruction fails, start with a clean session directory.
    fs.rmSync(tempDir, { recursive: true, force: true });
    fs.mkdirSync(tempDir, { recursive: true });
  }

  return session;
}

function saveExportSessionManifest(session) {
  if (!session?.manifestPath) return;
  const manifest = {
    chatName: CONFIG.chatName,
    totalUniqueMessages: session.totalUniqueMessages,
    nextChunkIndex: session.nextChunkIndex,
    chunkFiles: (session.chunkFiles || []).map((chunk) => ({
      passIndex: chunk.passIndex,
      fileName: path.basename(chunk.path),
      count: chunk.count,
    })),
    updatedAt: new Date().toISOString(),
  };
  fs.writeFileSync(
    session.manifestPath,
    JSON.stringify(manifest, null, 2),
    "utf-8",
  );
}

function cleanupExportSession(session) {
  if (!session?.tempDir) return;
  fs.rmSync(session.tempDir, { recursive: true, force: true });
}

// ──────────────────────────────────────────────
// Detect that Teams UI has loaded (robust fallback)
// ──────────────────────────────────────────────
async function detectTeamsLoaded(page) {
  const selectors = [
    '[data-tid="nav-bar"]',
    '[data-tid="nav-chat"]',
    '[data-tid="chat-list"]',
    '[data-testid="conversation-list-item"]',
    '[aria-label="Chat"]',
    'text="Chat"',
    // Generic fallback: look for any Teams-specific element
    '[data-automation-id="TeamsHub"]',
    ".main",
    "body",
  ];

  for (const sel of selectors) {
    try {
      await page.waitForSelector(sel, { timeout: 5_000 });
      return true;
    } catch {
      // try next
    }
  }
  return false;
}

// ──────────────────────────────────────────────
// Main entry point
// ──────────────────────────────────────────────
(async () => {
  let browser;
  let context;
  let page;
  let exportSession;
  let exportCompleted = false;

  try {
    // ── 1. Launch browser with persistent context ──
    log("Launching Chromium…");

    browser = await chromium.launch({
      headless: false, // show the browser window for manual login
      slowMo: 50, // small delay between actions for readability
    });

    // Reuse the same browser data directory so cookies/session survive.
    context = await browser.newContext({
      userAgent:
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 " +
        "(KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36",
      viewport: { width: 1280, height: 800 },
    });

    page = await context.newPage();
    page.setDefaultTimeout(CONFIG.pageLoadTimeoutMs);

    // ── 2. Navigate to Teams ──
    log("Navigating to Microsoft Teams…");
    await page.goto("https://teams.microsoft.com/v2/", {
      waitUntil: "domcontentloaded",
    });

    // ── 3. Wait for manual login if needed ──
    log("Waiting for login… (manually sign in if prompted, then wait here)");
    log("Press Enter in this terminal when you are logged in…");
    await waitForUser();

    // Verify we're actually on Teams by trying multiple selectors.
    const loaded = await detectTeamsLoaded(page);
    if (loaded) {
      log("Detected Teams UI – login successful.");
    } else {
      log("Warning – could not detect Teams UI via selectors.");
      log("Assuming login succeeded if the URL is teams.microsoft.com.");
      const currentUrl = page.url();
      if (!currentUrl.includes("teams.microsoft.com")) {
        log("ERROR – not on Teams. Aborting.");
        return;
      }
    }

    // ── 4. Navigate to Chat section ──
    log("Navigating to Chat section…");
    await navigateToChat(page);

    // ── 5. Open the target chat ──
    log(`Opening chat: "${CONFIG.chatName}"`);
    const chatFound = await openChatByName(page, CONFIG.chatName);
    if (!chatFound) {
      log("ERROR – Could not find the chat. Aborting.");
      return;
    }

    // ── 6. Wait for messages to appear, then scroll through history ──
    log("Waiting for chat messages to load…");
    const targetFrame = await waitForBestMessageFrame(page, 30_000);
    if (!targetFrame) {
      log(
        "Warning – could not detect a likely message frame within timeout. Proceeding with the main page, but extraction may fail.",
      );
    }

    const workingContext = targetFrame || page.mainFrame();
    const frameInfo = await inspectMessageContext(workingContext).catch(
      () => null,
    );
    if (frameInfo) {
      log(
        `Using message context: url=${truncateForLog(frameInfo.url, 120)} candidates=${frameInfo.messageCandidateCount} scrollables=${frameInfo.scrollableCount} textLength=${frameInfo.bodyTextLength} bestContainerMessages=${frameInfo.bestContainer?.messageCount || 0} bestRole=${frameInfo.bestContainer?.role || ""} bestAria=${truncateForLog(frameInfo.bestContainer?.ariaLabel || "", 60)}`,
      );
    }

    // Give the initial batch of messages time to render.
    await page.waitForTimeout(3000);

    const { htmlPath, jsonPath } = buildOutputPaths();
    exportSession = createExportSession();
    log(`Using temporary export directory ${exportSession.tempDir}`);
    if (exportSession.resumed) {
      log(
        `Resume mode: restored ${exportSession.totalUniqueMessages} messages from ${exportSession.chunkFiles.length} chunk files.`,
      );
    }

    // Try an initial extraction before any scrolling so we know whether we are in the right context.
    const initialMessages = await extractMessagesFromDom(workingContext);
    log(`Initial extraction found ${initialMessages.length} visible messages.`);

    // Scroll to the bottom first so we can scroll upward from there.
    log("Scrolling to the bottom of the chat…");
    await scrollToBottom(workingContext);

    // Now scroll upward to load older messages.
    log("Loading full chat history by scrolling up…");
    const totalMessages = await loadAllMessages(
      workingContext,
      exportSession,
      initialMessages,
    );
    log(`Collected ${totalMessages} unique messages.`);

    if (totalMessages === 0) {
      const debugPath = path.join(__dirname, "teams-debug-context.json");
      const debugInfo = await collectDebugContexts(page);
      fs.writeFileSync(debugPath, JSON.stringify(debugInfo, null, 2), "utf-8");
      log(`Wrote debug context to ${debugPath}`);
    }

    // ── 7. Build final export files from disk-backed chunks ──
    log(`Writing HTML output to ${htmlPath}`);
    await writeHtmlFromExportSession(htmlPath, exportSession);

    log(`Writing JSON to ${jsonPath}`);
    await writeJsonFromExportSession(jsonPath, exportSession);

    exportCompleted = true;
    if (CONFIG.cleanupTempAfterSuccess) {
      cleanupExportSession(exportSession);
      exportSession = null;
    } else {
      log(`Kept resume data in ${exportSession.tempDir}`);
    }

    log("✅ Export complete!");
    log(`   HTML: ${htmlPath}`);
    log(`   JSON: ${jsonPath}`);
  } catch (err) {
    log("❌ Error:", err.message);
    console.error(err);
    process.exitCode = 1;
  } finally {
    if (browser) await browser.close();
    if (exportSession && !exportCompleted) {
      log(
        `Keeping temporary export directory for resume/inspection: ${exportSession.tempDir}`,
      );
    }
  }
})();

// ──────────────────────────────────────────────
// Wait for user to finish login
// ──────────────────────────────────────────────
function waitForUser() {
  return new Promise((resolve) => {
    // In a TTY we can read stdin; in CI we just auto-resolve.
    const stdin = process.stdin;
    stdin.setRawMode(false);
    stdin.resume();

    const handler = (data) => {
      const text = data.toString().trim();
      if (text === "" || text.toLowerCase() === "y") {
        stdin.off("data", handler);
        resolve();
      }
    };
    stdin.on("data", handler);
  });
}

// ──────────────────────────────────────────────
// Navigate to the Chat section
// ──────────────────────────────────────────────
async function navigateToChat(page) {
  // Teams uses a left-side nav bar. Try several selectors.
  const selectors = [
    '[data-tid="nav-chat"]',
    'text="Chat"',
    '[aria-label="Chat"]',
    'a[data-tid="nav-chat"]',
  ];

  for (const sel of selectors) {
    try {
      await page.locator(sel).first().click({ timeout: 5000 });
      await page.waitForTimeout(1000);
      return;
    } catch {
      // try next selector
    }
  }

  // Fallback: press the keyboard shortcut or use the command bar.
  // Teams web: Ctrl+2 focuses Chat.
  await page.keyboard.press("Control+2");
  await page.waitForTimeout(2000);
}

// ──────────────────────────────────────────────
// Open a specific chat by name
// ──────────────────────────────────────────────
async function openChatByName(page, chatName) {
  const nameLower = chatName.toLowerCase();

  // ── Strategy 1: Search box ──
  const searchSelectors = [
    '[data-tid="chat-list-search-box"]',
    '[data-tid="searchBox"]',
    'input[placeholder*="Search"]',
    'input[aria-label*="search"]',
    'input[type="search"]',
  ];

  for (const sel of searchSelectors) {
    try {
      const box = await page.locator(sel).first();
      if (await box.isVisible({ timeout: 3000 })) {
        await box.click();
        await box.fill(chatName);
        await page.waitForTimeout(2000);
        const clicked = await tryClickMatchedChat(page, nameLower);
        if (clicked) return true;
        break;
      }
    } catch {
      // try next
    }
  }

  // ── Strategy 2: Type chat name to focus the chat list ──
  try {
    const mainArea = await page.locator('[data-tid="main-content"]').first();
    if (await mainArea.isVisible({ timeout: 3000 })) {
      await mainArea.click();
      await page.keyboard.type(chatName);
      await page.waitForTimeout(2000);
    }
  } catch {
    log("Could not type chat name via main area.");
  }

  // ── Strategy 3: Broad search for any element containing the chat name ──
  const found = await searchForChatByName(page, nameLower);
  if (found) return true;

  // ── Strategy 4: Manual fallback ──
  log("");
  log("⚠️  Could not find chat " + chatName + " automatically.");
  log(
    "Please open the chat manually in the browser window above, then press Enter.",
  );
  await waitForUser();
  await page.waitForTimeout(3000); // let the chat page load fully
  log("Assuming the correct chat is now open.");
  return true;
}

// ──────────────────────────────────────────────
// Search for a chat element by text content
// Runs JS directly in the browser context, so
// it sees the real DOM regardless of selectors.
// ──────────────────────────────────────────────
async function searchForChatByName(page, chatNameLower) {
  const found = await page.evaluate((name) => {
    // Common Teams chat item selectors.
    const selectors = [
      '[data-tid="chat-list-item"]',
      '[data-tid="chat-item"]',
      '[data-automation-id="ChatListEntry"]',
      '[data-automation-id="ConversationsListItem"]',
      '[data-testid="conversation-list-item"]',
      '[data-testid="chat-item"]',
      '[data-testid="chat-list-item"]',
      'li[role="option"]',
      'div[role="option"]',
      'div[class*="chatItem"]',
      'div[class*="chat-item"]',
      'div[class*="ChatItem"]',
      'div[class*="Chat-item"]',
      'div[class*="ConversationItem"]',
      'div[class*="conversationItem"]',
      "[data-tid]",
      "[data-automation-id]",
      "[data-testid]",
    ];

    for (const sel of selectors) {
      const items = document.querySelectorAll(sel);
      for (const item of items) {
        const text = item.textContent || "";
        if (text.toLowerCase().includes(name)) {
          item.click();
          return { found: true, selector: sel };
        }
      }
    }

    // Fallback: search every DOM element by text content.
    const all = document.querySelectorAll("*");
    for (const el of all) {
      // Only leaf-ish elements are likely to contain the chat name.
      const text = el.textContent || "";
      if (
        text.toLowerCase().includes(name) &&
        el.children.length < 5 &&
        el.offsetWidth > 30
      ) {
        // Click the nearest interactive container.
        const target =
          el.closest(
            "a, button, [role=button], [role=listitem], [role=option], [tabindex]",
          ) ||
          el.parentElement?.closest(
            "a, button, [role=button], [role=listitem], [role=option], [tabindex]",
          ) ||
          el;
        target.click();
        return { found: true, selector: "generic" };
      }
    }

    return { found: false };
  }, chatNameLower);

  if (found.found) {
    log(`Found and clicked chat using selector: ${found.selector}`);
    await page.waitForTimeout(3000);
    return true;
  }
  return false;
}

// After search/filter, click the first visible matching element.
async function tryClickMatchedChat(page, nameLower) {
  const result = await page.evaluate((name) => {
    const all = document.querySelectorAll("*");
    for (const el of all) {
      const text = el.textContent || "";
      if (
        text.toLowerCase().includes(name) &&
        el.offsetWidth > 0 &&
        el.offsetHeight > 0
      ) {
        el.click();
        return { found: true };
      }
    }
    return { found: false };
  }, nameLower);

  if (result.found) {
    await page.waitForTimeout(2000);
    return true;
  }
  return false;
}

// ──────────────────────────────────────────────
// Scroll to the bottom of the message list
// ──────────────────────────────────────────────
// ──────────────────────────────────────────────
// Helpers to find the chat message container in the page
// ──────────────────────────────────────────────
function messageContainerSelectors() {
  return [
    "#chat-pane-list",
    '[data-tid="message-list"]',
    '[data-tid="messageList"]',
    '[data-testid="message-list"]',
    '[data-automation-id*="messageList"]',
    '[data-automation-id*="messagePane"]',
    '[data-automation-id*="chat-pane"]',
    'div[role="log"][aria-label*="Messages"]',
    'div[role="log"]',
    '[aria-label="Messages"]',
    '[aria-label*="Messages"]',
    '[aria-label*="Conversation"]',
    '[class*="messageList"]',
    '[class*="chat-scrollable__messages"]',
    'div[role="list"]',
    'div[role="listbox"]',
  ];
}

function messageItemSelectors() {
  return [
    '[data-tid="message-item"]',
    '[data-tid*="message"]',
    '[data-testid*="message"]',
    '[data-automation-id*="message"]',
    '[data-item-type="message"]',
    "[data-message-id]",
    "[data-messageid]",
    '[id*="chat-pane-listitem"]',
    '[id*="message"]',
    'div[class*="messageItem"]',
    'div[class*="message-item"]',
    'div[class*="ts-message"]',
    'div[class*="ChatMessage"]',
    'div[class*="chatMessage"]',
    'li[role="listitem"]',
    'div[role="listitem"]',
    "article",
  ];
}

function truncateForLog(text, maxLength = 80) {
  if (!text) return "";
  return text.length <= maxLength ? text : text.slice(0, maxLength - 3) + "...";
}

async function inspectMessageContext(frameOrPage) {
  return await frameOrPage.evaluate(
    ({ containerSelectors, itemSelectors }) => {
      function countMessageCandidates(root) {
        let total = 0;
        for (const sel of itemSelectors) {
          try {
            total += root.querySelectorAll(sel).length;
          } catch (e) {}
        }
        return total;
      }

      function collectMatchedContainers() {
        const matched = [];
        for (const sel of containerSelectors) {
          try {
            const nodes = Array.from(document.querySelectorAll(sel));
            matched.push({ selector: sel, count: nodes.length });
          } catch (e) {
            matched.push({ selector: sel, count: 0 });
          }
        }
        return matched;
      }

      function findBestContainer() {
        const seen = new Set();
        const candidates = [];

        for (const sel of containerSelectors) {
          try {
            document.querySelectorAll(sel).forEach((node) => {
              if (!seen.has(node)) {
                seen.add(node);
                candidates.push(node);
              }
            });
          } catch (e) {}
        }

        const scored = candidates.map((el) => {
          const messageCount = countMessageCandidates(el);
          const textLength = (el.innerText || el.textContent || "").trim()
            .length;
          const isScrollable = el.scrollHeight > el.clientHeight;
          const ariaLabel = el.getAttribute("aria-label") || "";
          const role = el.getAttribute("role") || "";
          const score =
            messageCount * 25 +
            Math.min(textLength / 50, 50) +
            (isScrollable ? 30 : 0) +
            (role === "log" ? 25 : 0) +
            (/messages/i.test(ariaLabel) ? 30 : 0) +
            (el.id === "chat-pane-list" ? 100 : 0);

          return {
            el,
            score,
            messageCount,
            textLength,
            isScrollable,
            ariaLabel,
            role,
          };
        });

        scored.sort((a, b) => b.score - a.score);
        return scored[0] || null;
      }

      const scrollables = Array.from(
        document.querySelectorAll("div, section, main"),
      ).filter(
        (el) => el.scrollHeight > el.clientHeight && el.clientHeight > 120,
      );

      const bodyText = (document.body?.innerText || "").trim();
      const best = findBestContainer();

      let sampleTexts = [];
      if (best?.el) {
        const samples = [];
        for (const sel of itemSelectors) {
          try {
            best.el.querySelectorAll(sel).forEach((node) => {
              const text = (node.textContent || "").trim();
              if (text) samples.push(text.replace(/\s+/g, " ").slice(0, 180));
            });
          } catch (e) {}
        }
        sampleTexts = Array.from(new Set(samples)).slice(0, 5);
      }

      return {
        url: location.href,
        title: document.title || "",
        messageCandidateCount: countMessageCandidates(document),
        scrollableCount: scrollables.length,
        bodyTextLength: bodyText.length,
        bodyPreview: bodyText.slice(0, 500),
        matchedContainers: collectMatchedContainers(),
        bestContainer: best
          ? {
              score: best.score,
              messageCount: best.messageCount,
              textLength: best.textLength,
              isScrollable: best.isScrollable,
              ariaLabel: best.ariaLabel,
              role: best.role,
            }
          : null,
        sampleTexts,
      };
    },
    {
      containerSelectors: messageContainerSelectors(),
      itemSelectors: messageItemSelectors(),
    },
  );
}

async function waitForBestMessageFrame(
  page,
  timeoutMs = 30000,
  pollInterval = 800,
) {
  const start = Date.now();
  let bestFrame = null;
  let bestScore = -1;

  while (Date.now() - start < timeoutMs) {
    const frames = page.frames();
    for (const frame of frames) {
      try {
        const info = await inspectMessageContext(frame);
        const bestContainerMessageCount = info.bestContainer?.messageCount || 0;
        const score =
          bestContainerMessageCount * 50 +
          info.messageCandidateCount * 5 +
          info.matchedContainers.reduce((sum, entry) => sum + entry.count, 0) *
            5 +
          Math.min(info.scrollableCount, 5) +
          Math.min(Math.floor(info.bodyTextLength / 500), 10);

        if (score > bestScore) {
          bestScore = score;
          bestFrame = frame;
        }

        if (bestContainerMessageCount > 0) {
          return frame;
        }
      } catch (e) {
        // ignore frame errors
      }
    }

    await page.waitForTimeout(pollInterval);
  }

  return bestScore > 0 ? bestFrame : null;
}

async function collectDebugContexts(page) {
  const results = [];
  const frames = page.frames();

  for (let i = 0; i < frames.length; i++) {
    const frame = frames[i];
    try {
      const info = await inspectMessageContext(frame);
      results.push({ index: i, ...info });
    } catch (error) {
      results.push({
        index: i,
        url: frame.url(),
        error: error.message,
      });
    }
  }

  return results;
}

// ──────────────────────────────────────────────
// Scroll helper that operates inside the page to avoid brittle selectors
// ──────────────────────────────────────────────
async function scrollToBottom(frameOrPage) {
  await frameOrPage.evaluate(
    ({ containerSelectors, itemSelectors }) => {
      function countMessageCandidates(root) {
        let total = 0;
        for (const sel of itemSelectors) {
          try {
            total += root.querySelectorAll(sel).length;
          } catch (e) {}
        }
        return total;
      }

      function findContainer() {
        const seen = new Set();
        const candidates = [];

        for (const sel of containerSelectors) {
          try {
            document.querySelectorAll(sel).forEach((node) => {
              if (!seen.has(node)) {
                seen.add(node);
                candidates.push(node);
              }
            });
          } catch (e) {}
        }

        const scored = candidates.map((el) => ({
          el,
          score:
            countMessageCandidates(el) * 25 +
            (el.innerText || el.textContent || "").trim().length / 50 +
            (el.scrollHeight > el.clientHeight ? 30 : 0) +
            ((el.getAttribute("role") || "") === "log" ? 25 : 0) +
            (/messages/i.test(el.getAttribute("aria-label") || "") ? 30 : 0) +
            (el.id === "chat-pane-list" ? 100 : 0),
        }));

        scored.sort((a, b) => b.score - a.score);
        if (scored[0]?.el) return scored[0].el;

        const generic = Array.from(
          document.querySelectorAll("div, section, main"),
        ).filter(
          (el) => el.scrollHeight > el.clientHeight && el.clientHeight > 120,
        );
        return generic[0] || document.scrollingElement || document.body;
      }

      function findScrollableContainer(base) {
        let current = base;
        while (current) {
          if (
            current.scrollHeight > current.clientHeight + 5 &&
            current.clientHeight > 120
          ) {
            return current;
          }
          current = current.parentElement;
        }
        return document.scrollingElement || document.body;
      }

      const baseContainer = findContainer();
      const scrollContainer = findScrollableContainer(baseContainer);
      if (!scrollContainer) return;
      try {
        scrollContainer.scrollTop = scrollContainer.scrollHeight;
      } catch (e) {}
    },
    {
      containerSelectors: messageContainerSelectors(),
      itemSelectors: messageItemSelectors(),
    },
  );

  await waitForContextTimeout(frameOrPage, 500);
}

async function waitForContextTimeout(frameOrPage, ms) {
  if (typeof frameOrPage.waitForTimeout === "function") {
    await frameOrPage.waitForTimeout(ms);
    return;
  }
  await new Promise((resolve) => setTimeout(resolve, ms));
}

function buildVisibleWindowSignature(messages) {
  if (!Array.isArray(messages) || messages.length === 0) {
    return "empty";
  }

  const first = messages.slice(0, 3).map(buildMessageIdentity);
  const last = messages.slice(-3).map(buildMessageIdentity);
  return `${messages.length}|${first.join("|")}|${last.join("|")}`;
}

async function waitForPendingHistoryLoad(frameOrPage, baselineMessages) {
  let bestMessages = Array.isArray(baselineMessages) ? baselineMessages : [];
  let lastSignature = buildVisibleWindowSignature(bestMessages);
  let stablePolls = 0;
  let waitedMs = 0;

  while (waitedMs < CONFIG.extraLoadTimeoutMs) {
    await waitForContextTimeout(frameOrPage, CONFIG.extraLoadPollMs);
    waitedMs += CONFIG.extraLoadPollMs;

    const messages = await extractMessagesFromDom(frameOrPage);
    const signature = buildVisibleWindowSignature(messages);

    if (signature !== lastSignature) {
      bestMessages = messages;
      lastSignature = signature;
      stablePolls = 0;
      continue;
    }

    stablePolls++;
    if (stablePolls >= 2) {
      break;
    }
  }

  return { messages: bestMessages, waitedMs };
}

// ──────────────────────────────────────────────
// Load all messages by scrolling upward (robust page.evaluate approach)
// ──────────────────────────────────────────────
async function loadAllMessages(
  frameOrPage,
  exportSession,
  initialMessages = [],
) {
  let lastUniqueCount = persistMessagesChunk(exportSession, initialMessages, 0);
  let stabilizationCount = 0;
  let topOrNoMovementCount = 0;
  let iterations = 0;

  if (lastUniqueCount > 0) {
    log(`  Initial persisted messages: ${lastUniqueCount}`);
  }

  for (let scroll = 0; scroll < CONFIG.maxScrolls; scroll++) {
    iterations++;
    let scrollResult = null;

    try {
      scrollResult = await frameOrPage.evaluate(
        ({ containerSelectors, itemSelectors, dist }) => {
          function countMessageCandidates(root) {
            let total = 0;
            for (const sel of itemSelectors) {
              try {
                total += root.querySelectorAll(sel).length;
              } catch (e) {}
            }
            return total;
          }

          function findContainer() {
            const seen = new Set();
            const candidates = [];

            for (const sel of containerSelectors) {
              try {
                document.querySelectorAll(sel).forEach((node) => {
                  if (!seen.has(node)) {
                    seen.add(node);
                    candidates.push(node);
                  }
                });
              } catch (e) {}
            }

            const scored = candidates.map((el) => ({
              el,
              score:
                countMessageCandidates(el) * 25 +
                (el.innerText || el.textContent || "").trim().length / 50 +
                (el.scrollHeight > el.clientHeight ? 30 : 0) +
                ((el.getAttribute("role") || "") === "log" ? 25 : 0) +
                (/messages/i.test(el.getAttribute("aria-label") || "")
                  ? 30
                  : 0) +
                (el.id === "chat-pane-list" ? 100 : 0),
            }));

            scored.sort((a, b) => b.score - a.score);
            if (scored[0]?.el) return scored[0].el;

            const generic = Array.from(
              document.querySelectorAll("div, section, main"),
            ).filter(
              (el) =>
                el.scrollHeight > el.clientHeight && el.clientHeight > 120,
            );
            return generic[0] || document.scrollingElement || document.body;
          }

          function findScrollableContainer(base) {
            let current = base;
            while (current) {
              if (
                current.scrollHeight > current.clientHeight + 5 &&
                current.clientHeight > 120
              ) {
                return current;
              }
              current = current.parentElement;
            }
            return document.scrollingElement || document.body;
          }

          const baseContainer = findContainer();
          const container = findScrollableContainer(baseContainer);
          if (!container) {
            return { ok: false, reason: "no-container" };
          }

          const beforeTop = container.scrollTop || 0;
          container.scrollTop = Math.max(0, beforeTop - dist);
          const afterTop = container.scrollTop || 0;

          return {
            ok: true,
            beforeTop,
            afterTop,
            scrollHeight: container.scrollHeight || 0,
            clientHeight: container.clientHeight || 0,
            textLength: (
              baseContainer.innerText ||
              baseContainer.textContent ||
              ""
            ).trim().length,
            messageCandidates: countMessageCandidates(baseContainer),
          };
        },
        {
          containerSelectors: messageContainerSelectors(),
          itemSelectors: messageItemSelectors(),
          dist: CONFIG.scrollUpDistance,
        },
      );
    } catch (e) {
      log(`  Scroll ${scroll + 1}: failed to scroll context (${e.message})`);
      break;
    }

    if (!scrollResult?.ok) {
      log(`  Scroll ${scroll + 1}: no scrollable message container found.`);
      break;
    }

    await waitForContextTimeout(frameOrPage, CONFIG.scrollDelayMs);

    let visibleMessages = await extractMessagesFromDom(frameOrPage);
    let beforePersistCount = exportSession.totalUniqueMessages;
    let totalUniqueCount = persistMessagesChunk(
      exportSession,
      visibleMessages,
      scroll + 1,
    );
    let newUniqueCount = totalUniqueCount - beforePersistCount;
    const noMovement = scrollResult.afterTop === scrollResult.beforeTop;
    const reachedTop = scrollResult.afterTop <= 0;

    if (newUniqueCount === 0) {
      const pending = await waitForPendingHistoryLoad(
        frameOrPage,
        visibleMessages,
      );
      if (pending.waitedMs > 0) {
        visibleMessages = pending.messages;
        beforePersistCount = exportSession.totalUniqueMessages;
        totalUniqueCount = persistMessagesChunk(
          exportSession,
          visibleMessages,
          scroll + 1,
        );
        newUniqueCount = totalUniqueCount - beforePersistCount;
        if (newUniqueCount > 0) {
          log(
            `  Scroll ${scroll + 1}: late load detected after ${pending.waitedMs}ms, persisted ${newUniqueCount} extra messages.`,
          );
        }
      }
    }

    if (newUniqueCount > 0) {
      log(
        `  Scroll ${scroll + 1}: ${visibleMessages.length} visible, ${totalUniqueCount} unique total (new: ${newUniqueCount}, top ${scrollResult.beforeTop} -> ${scrollResult.afterTop})`,
      );
      lastUniqueCount = totalUniqueCount;
      stabilizationCount = 0;
      topOrNoMovementCount = 0;
    } else {
      stabilizationCount++;
      topOrNoMovementCount =
        reachedTop || noMovement ? topOrNoMovementCount + 1 : 0;
      log(
        `  Scroll ${scroll + 1}: no new unique messages (visible=${visibleMessages.length}, total=${lastUniqueCount}, top ${scrollResult.beforeTop} -> ${scrollResult.afterTop}, stabilization: ${stabilizationCount}/${CONFIG.stabilizationThreshold}, top/no-move: ${topOrNoMovementCount}/${CONFIG.topStabilizationThreshold})`,
      );
      if (
        stabilizationCount >= CONFIG.stabilizationThreshold &&
        topOrNoMovementCount >= CONFIG.topStabilizationThreshold
      ) {
        log("Message list appears fully loaded – stopping scroll.");
        break;
      }
    }
  }

  if (iterations >= CONFIG.maxScrolls) {
    log(
      `Warning – reached maxScrolls=${CONFIG.maxScrolls} while exporting. Increase CONFIG.maxScrolls if the chat still looks incomplete.`,
    );
  }

  return exportSession.totalUniqueMessages;
}

// ──────────────────────────────────────────────
// Extract messages from the Teams DOM using robust heuristics
// This runs a script in the page context to find message nodes and
// return serializable objects (author, timestamp, contentHtml).
// ──────────────────────────────────────────────
async function extractMessagesFromDom(frameOrPage) {
  const messages = await frameOrPage.evaluate(
    ({ containerSelectors, itemSelectors }) => {
      const authorSelectors = [
        '[data-tid="message-author-name"]',
        '[data-tid="message-author"]',
        '[data-tid*="sender"]',
        '[data-tid*="author"]',
        '[aria-label*="From"]',
        '[aria-label*="profile card"]',
        'button[aria-label*="profile"]',
        "strong",
        ".sender",
        ".author",
        '[data-automation-id*="sender"]',
        '[data-automation-id*="author"]',
        '[class*="displayName"]',
      ];

      const timeSelectors = [
        '[id^="timestamp-"]',
        "time",
        "[datetime]",
        '[data-tid="message-timestamp"]',
        '[class*="timestamp"]',
        '[class*="time"]',
        '[aria-label*="time"]',
        '[aria-label*="sent"]',
      ];

      const contentSelectors = [
        '[id^="message-body-"] [id^="content-"]',
        '[id^="message-body-"]',
        '[data-tid="message-body"]',
        '[data-tid*="body"]',
        '[class*="messageBody"]',
        '[class*="message-body"]',
        '[class*="message-content"]',
        '[class*="messageText"]',
        '[class*="content"]',
        ".ts-message-text",
        ".replyBody",
        ".content",
        ".body",
        '[data-automation-id="messageBody"]',
        '[data-automation-id*="messageBody"]',
      ];

      function normalizeWhitespace(text) {
        return (text || "").replace(/\s+/g, " ").trim();
      }

      function countMessageCandidates(root) {
        let total = 0;
        for (const sel of itemSelectors) {
          try {
            total += root.querySelectorAll(sel).length;
          } catch (e) {}
        }
        return total;
      }

      function findBestContainer() {
        const seen = new Set();
        const candidates = [];

        for (const sel of containerSelectors) {
          try {
            document.querySelectorAll(sel).forEach((node) => {
              if (!seen.has(node)) {
                seen.add(node);
                candidates.push(node);
              }
            });
          } catch (e) {}
        }

        const scored = candidates.map((el) => {
          const messageCount = countMessageCandidates(el);
          const textLength = normalizeWhitespace(
            el.innerText || el.textContent || "",
          ).length;
          const isScrollable = el.scrollHeight > el.clientHeight;
          const ariaLabel = el.getAttribute("aria-label") || "";
          const role = el.getAttribute("role") || "";
          const score =
            messageCount * 25 +
            Math.min(textLength / 50, 50) +
            (isScrollable ? 30 : 0) +
            (role === "log" ? 25 : 0) +
            (/messages/i.test(ariaLabel) ? 30 : 0) +
            (el.id === "chat-pane-list" ? 100 : 0);
          return { el, score };
        });

        scored.sort((a, b) => b.score - a.score);
        if (scored[0]?.el) return scored[0].el;

        const generic = Array.from(
          document.querySelectorAll("div, section, main"),
        ).filter(
          (el) => el.scrollHeight > el.clientHeight && el.clientHeight > 120,
        );
        return generic[0] || document.scrollingElement || document.body;
      }

      function isLikelyAuthor(text) {
        const value = normalizeWhitespace(text);
        if (!value) return false;
        if (value.length > 80) return false;
        if (/https?:\/\//i.test(value)) return false;
        if (/\{|\}|\[|\]/.test(value)) return false;
        if (/^\d{4}-\d{2}-\d{2}/.test(value)) return false;
        if (/^\d{1,2}[:/]\d{1,2}/.test(value)) return false;
        return /[A-Za-zÀ-ÿ]/.test(value);
      }

      function hasSignal(el) {
        if (!el) return false;
        if (
          el.matches?.(
            '[data-message-id], [data-messageid], [data-item-type="message"]',
          )
        )
          return true;
        if ((el.id || "").includes("chat-pane-listitem")) return true;
        for (const s of authorSelectors.concat(
          timeSelectors,
          contentSelectors,
        )) {
          try {
            if (el.querySelector(s)) return true;
          } catch (e) {}
        }
        const text = normalizeWhitespace(el.textContent || "");
        return /meeting started|meeting ended|started recording|stopped recording|recording stopped|recording has been saved/i.test(
          text,
        );
      }

      function getTopLevelItems(container) {
        const directChildren = Array.from(container.children || []).filter(
          (child) => hasSignal(child),
        );
        if (directChildren.length > 0) {
          return directChildren;
        }

        const topLevel = [];
        const seen = new Set();
        for (const sel of itemSelectors) {
          try {
            container.querySelectorAll(sel).forEach((node) => {
              let current = node;
              while (current && current.parentElement !== container) {
                current = current.parentElement;
              }
              const target = current || node;
              if (target && !seen.has(target) && hasSignal(target)) {
                seen.add(target);
                topLevel.push(target);
              }
            });
          } catch (e) {}
        }

        if (topLevel.length > 0) {
          return topLevel;
        }

        return Array.from(container.children || []).filter(
          (child) => normalizeWhitespace(child.textContent || "").length > 0,
        );
      }

      function replaceElementWithText(el, text) {
        const replacement = document.createTextNode(text || "");
        el.replaceWith(replacement);
      }

      function escapeHtmlText(text) {
        return (text || "")
          .replace(/&/g, "&amp;")
          .replace(/</g, "&lt;")
          .replace(/>/g, "&gt;")
          .replace(/"/g, "&quot;")
          .replace(/'/g, "&#39;");
      }

      function buildSystemContentHtml(text) {
        const cleaned = normalizeWhitespace(text)
          .replace(
            /^(monday|tuesday|wednesday|thursday|friday|saturday|sunday)\s+\d{1,2}:\d{2}(?:\s*[ap]m)?\s*/i,
            "",
          )
          .replace(
            /^\d{1,2}\/\d{1,2}(?:\/\d{2,4})?\s+\d{1,2}:\d{2}(?:\s*[ap]m)?\s*/i,
            "",
          )
          .replace(/\bview recap\b.*$/i, "")
          .replace(/\bcontent\b\s+transcript.*$/i, "")
          .replace(/\btranscript\b.*$/i, "")
          .replace(/\bexpires in\b.*$/i, "")
          .trim();
        return cleaned ? `<p>${escapeHtmlText(cleaned)}</p>` : "";
      }

      function sanitizeContentNode(sourceNode, removeSelectors = []) {
        const clone = sourceNode.cloneNode(true);

        clone.querySelectorAll("script, style, svg").forEach((n) => n.remove());
        removeSelectors.forEach((sel) => {
          try {
            clone.querySelectorAll(sel).forEach((n) => n.remove());
          } catch (e) {}
        });
        clone
          .querySelectorAll(
            '[data-testid*="meeting-recap-chiclet"], [data-tid="apc-renderer"], [data-tid="apc-body"], [data-tid="apc-item-renderer"], [data-tid="quoted-reply-card"] button, [data-tid="code-block-deserializer-copy-button"], [data-tid="expand-control-message"]',
          )
          .forEach((n) => n.remove());

        clone
          .querySelectorAll(
            '[itemtype="http://schema.skype.com/Mention"], [aria-label*="Mentioned"]',
          )
          .forEach((n) => {
            replaceElementWithText(n, normalizeWhitespace(n.textContent || ""));
          });

        clone
          .querySelectorAll(
            '[data-tid="emoticon-renderer"], img[itemtype="http://schema.skype.com/Emoji"], img[src*="personal-expressions"]',
          )
          .forEach((n) => {
            const text =
              n.getAttribute?.("alt") ||
              n.querySelector?.("img[alt]")?.getAttribute("alt") ||
              n.textContent ||
              "";
            replaceElementWithText(n, text || "");
          });

        clone.querySelectorAll("img").forEach((img) => {
          const src = img.getAttribute("src") || "";
          const orig = img.getAttribute("data-orig-src") || "";
          if (src.startsWith("blob:") && orig) {
            img.setAttribute("src", orig);
          }
          if (
            img.getAttribute("itemtype") === "http://schema.skype.com/Emoji"
          ) {
            const text = img.getAttribute("alt") || "";
            replaceElementWithText(img, text);
          }
        });

        clone.querySelectorAll("button").forEach((button) => {
          const text = normalizeWhitespace(button.textContent || "");
          const isMentionLike =
            /mentioned/i.test(button.getAttribute("aria-label") || "") ||
            button.querySelector(
              '[itemtype="http://schema.skype.com/Mention"]',
            );
          if (isMentionLike && text) {
            replaceElementWithText(button, text);
          } else if (!button.closest("a")) {
            button.remove();
          }
        });

        clone.querySelectorAll("*").forEach((node) => {
          Array.from(node.attributes || []).forEach((attr) => {
            const name = attr.name.toLowerCase();
            const keep = [
              "href",
              "src",
              "alt",
              "title",
              "target",
              "rel",
              "width",
              "height",
            ];
            if (!keep.includes(name)) {
              node.removeAttribute(attr.name);
            }
          });
        });

        let html = clone.innerHTML
          .replace(/<script[\s\S]*?<\/script>/gi, "")
          .replace(/<style[\s\S]*?<\/style>/gi, "")
          .replace(/<p>\s*<\/p>/gi, "")
          .trim();

        html = html.replace(/(<br\s*\/?>\s*){3,}/gi, "<br><br>");
        return html;
      }

      const container = findBestContainer();
      const items = getTopLevelItems(container);
      const mapped = [];

      for (let index = 0; index < items.length; index++) {
        const el = items[index];
        const plainText = normalizeWhitespace(el.textContent || "");
        if (!plainText) continue;

        let author = "";
        let hasAuthor = false;
        for (const s of authorSelectors) {
          try {
            const a = el.querySelector(s);
            const text = normalizeWhitespace(a?.textContent || "");
            if (text && isLikelyAuthor(text)) {
              author = text;
              hasAuthor = true;
              break;
            }
          } catch (e) {}
        }

        let timestamp = "";
        let hasTimestamp = false;
        let timestampNode = null;
        for (const s of timeSelectors) {
          try {
            const t = el.querySelector(s);
            const text = normalizeWhitespace(
              t?.getAttribute?.("datetime") || t?.textContent || "",
            );
            if (text) {
              timestamp = text;
              hasTimestamp = true;
              timestampNode = t;
              break;
            }
          } catch (e) {}
        }

        let contentNode = null;
        let hasContentSelector = false;
        for (const s of contentSelectors) {
          try {
            const c = el.querySelector(s);
            if (c && normalizeWhitespace(c.textContent || c.innerHTML || "")) {
              contentNode = c;
              hasContentSelector = true;
              break;
            }
          } catch (e) {}
        }

        const messageId =
          el.getAttribute("data-message-id") ||
          el.getAttribute("data-messageid") ||
          (el.getAttribute("data-item-type") === "message" && el.id) ||
          contentNode?.id ||
          timestampNode?.id ||
          el.id ||
          "";

        const systemLike =
          /meeting started|meeting ended|started recording|stopped recording|recording stopped|recording has been saved|was invited|named the meeting/i.test(
            plainText,
          );

        const removeSelectors = authorSelectors.concat(timeSelectors);
        let contentHtml = "";
        if (systemLike) {
          contentHtml = buildSystemContentHtml(plainText);
        } else if (contentNode) {
          contentHtml = sanitizeContentNode(contentNode, []);
        } else {
          contentHtml = sanitizeContentNode(el, removeSelectors);
        }

        if (!contentHtml) continue;

        const looksLikeMessage =
          hasContentSelector || hasTimestamp || !!messageId || systemLike;

        if (!looksLikeMessage) continue;

        const isSystem = systemLike || (!hasAuthor && hasTimestamp);

        mapped.push({
          author: isSystem ? "System" : author || "Unknown",
          timestamp: timestamp || "",
          contentHtml,
          plainText,
          hasAuthor,
          hasTimestamp,
          hasContentSelector,
          isSystem,
          messageId,
          domIndex: index,
        });
      }

      let previousAuthor = "Unknown";
      return mapped.map((m) => {
        let author = m.author;
        if (
          author === "Unknown" &&
          !m.isSystem &&
          m.hasContentSelector &&
          previousAuthor !== "Unknown"
        ) {
          author = previousAuthor;
        }
        if (author !== "Unknown") {
          previousAuthor = author;
        }
        return {
          author: m.isSystem && author === "Unknown" ? "System" : author,
          timestamp: m.timestamp,
          contentHtml: m.contentHtml,
          _messageId: m.messageId,
          _domIndex: m.domIndex,
          _plainText: m.plainText,
          _isSystem: m.isSystem,
        };
      });
    },
    {
      containerSelectors: messageContainerSelectors(),
      itemSelectors: messageItemSelectors(),
    },
  );

  return messages;
}

function buildMessageIdentity(msg) {
  const id = (msg._messageId || "").trim();
  const timestamp = (msg.timestamp || "").trim();
  const plain = (msg._plainText || msg.contentHtml || "")
    .replace(/<[^>]+>/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 260)
    .toLowerCase();
  const author = (msg.author || "").trim().toLowerCase();

  let rawIdentity = "";
  if (id) {
    rawIdentity = `id:${id}`;
  } else if (timestamp) {
    rawIdentity = `ts:${timestamp}|${plain}`;
  } else {
    rawIdentity = `sig:${author}|${plain}`;
  }

  return crypto.createHash("sha1").update(rawIdentity).digest("hex");
}

function stripInternalMessageFields(message) {
  return {
    author: message.author,
    timestamp: message.timestamp,
    contentHtml: message.contentHtml,
  };
}

function persistMessagesChunk(exportSession, messages, passIndex) {
  if (!exportSession) return 0;

  const chunkMessages = [];
  const newKeys = [];
  for (const msg of messages || []) {
    const key = buildMessageIdentity(msg);
    if (exportSession.seenKeys.has(key)) continue;
    exportSession.seenKeys.add(key);
    newKeys.push(key);
    chunkMessages.push(stripInternalMessageFields(msg));
  }

  if (chunkMessages.length === 0) {
    return exportSession.totalUniqueMessages;
  }

  const chunkIndex = exportSession.nextChunkIndex++;
  const chunkPath = path.join(
    exportSession.tempDir,
    `chunk-${String(chunkIndex).padStart(5, "0")}.json`,
  );
  fs.writeFileSync(chunkPath, JSON.stringify(chunkMessages), "utf-8");

  if (newKeys.length > 0) {
    fs.appendFileSync(
      exportSession.seenKeysPath,
      `${newKeys.join("\n")}\n`,
      "utf-8",
    );
  }

  exportSession.chunkFiles.push({
    passIndex: chunkIndex,
    sourcePassIndex: passIndex,
    path: chunkPath,
    count: chunkMessages.length,
  });
  exportSession.totalUniqueMessages += chunkMessages.length;
  saveExportSessionManifest(exportSession);

  return exportSession.totalUniqueMessages;
}

function getOrderedChunkFiles(exportSession) {
  return [...(exportSession?.chunkFiles || [])].sort(
    (a, b) => b.passIndex - a.passIndex,
  );
}

async function writeToStream(stream, chunk) {
  if (!chunk) return;
  if (stream.write(chunk)) return;

  await new Promise((resolve, reject) => {
    const onDrain = () => {
      cleanup();
      resolve();
    };
    const onError = (error) => {
      cleanup();
      reject(error);
    };
    const cleanup = () => {
      stream.off("drain", onDrain);
      stream.off("error", onError);
    };

    stream.once("drain", onDrain);
    stream.once("error", onError);
  });
}

function buildHtmlDocumentPrefix(messageCount) {
  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Teams Chat Export</title>
<style>
  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    font-family: "Segoe UI", "SegoeUI", "Helvetica Neue", Helvetica, Arial, sans-serif;
    background: #f3f3f3;
    color: #1a1a1a;
    line-height: 1.5;
    padding: 24px 16px;
  }
  .chat-container {
    max-width: 900px;
    margin: 0 auto;
    background: #ffffff;
    border-radius: 12px;
    box-shadow: 0 2px 12px rgba(0, 0, 0, 0.08);
    overflow: hidden;
  }
  .chat-header {
    background: linear-gradient(135deg, #5b4cc4, #7c6dd4);
    color: #fff;
    padding: 24px 32px;
  }
  .chat-header h1 {
    font-size: 22px;
    font-weight: 600;
    margin-bottom: 4px;
  }
  .chat-header p {
    font-size: 13px;
    opacity: 0.85;
  }
  .message-list {
    padding: 16px 24px 32px;
  }
  .message-group {
    margin-bottom: 4px;
  }
  .message-group + .message-group.group-separated {
    margin-top: 16px;
  }
  .message {
    display: flex;
    gap: 10px;
    padding: 8px 12px;
    border-radius: 8px;
    transition: background 0.15s;
  }
  .message:hover {
    background: #f7f7f8;
  }
  .avatar {
    flex-shrink: 0;
    width: 36px;
    height: 36px;
    border-radius: 50%;
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 15px;
    font-weight: 600;
    color: #fff;
    margin-top: 2px;
  }
  .avatar.hidden {
    visibility: hidden;
  }
  .message-body-area {
    flex: 1;
    min-width: 0;
  }
  .message-meta {
    font-size: 12px;
    color: #666;
    margin-bottom: 2px;
  }
  .message-author {
    font-weight: 600;
    color: #333;
  }
  .message-bubble {
    display: inline-block;
    background: #fff;
    border: 1px solid #e5e5e5;
    border-radius: 8px;
    padding: 10px 14px;
    box-shadow: 0 1px 3px rgba(0, 0, 0, 0.04);
    word-wrap: break-word;
    overflow-wrap: break-word;
  }
  .message-bubble a {
    color: #3b5bdb;
    text-decoration: none;
  }
  .message-bubble a:hover {
    text-decoration: underline;
  }
  .message.system .message-bubble {
    background: #fef9f0;
    border-color: #fde68a;
    font-style: italic;
    color: #92400e;
  }
  .chat-footer {
    text-align: center;
    padding: 16px;
    font-size: 12px;
    color: #999;
    border-top: 1px solid #eee;
  }
</style>
</head>
<body>
<div class="chat-container">
  <div class="chat-header">
    <h1>${escapeHtml(CONFIG.chatName)}</h1>
    <p>Teams Chat Export · ${messageCount} messages</p>
  </div>
  <div class="message-list">
`;
}

function buildHtmlDocumentSuffix() {
  return `  </div>
  <div class="chat-footer">
    Exported on ${new Date().toISOString().split("T")[0]} · Teams Chat Exporter
  </div>
</div>
</body>
</html>`;
}

function avatarPalette() {
  return [
    "#5b4cc4",
    "#e86341",
    "#0078d4",
    "#00b7c3",
    "#6bb500",
    "#e3008c",
    "#8764b8",
    "#ca5010",
    "#0054a6",
    "#8764b8",
  ];
}

function renderMessageHtml(message, state) {
  const author = message.author || "Unknown";
  const isSystem = ["teams", "bot", "system"].includes(author.toLowerCase());
  const authorChanged = author !== state.currentAuthor;

  if (!state.authorColors.has(author)) {
    const colors = avatarPalette();
    state.authorColors.set(
      author,
      colors[state.authorColors.size % colors.length],
    );
  }

  let html = "";
  if (authorChanged) {
    if (state.hasOpenGroup) {
      html += "  </div>\n";
    }
    html += state.hasOpenedAnyGroup
      ? '  <div class="message-group group-separated">\n'
      : '  <div class="message-group">\n';
    state.hasOpenGroup = true;
    state.hasOpenedAnyGroup = true;
    state.currentAuthor = author;
  } else {
    html += "\n";
  }

  const color = state.authorColors.get(author) || "#5b4cc4";
  const initial = (author || "?")[0].toUpperCase();
  const avatarClass = authorChanged ? "" : "hidden";
  const systemClass = isSystem ? " system" : "";

  html += `    <div class="message${systemClass}">\n`;
  html += `      <div class="avatar ${avatarClass}" style="background:${color}">${escapeHtml(initial)}</div>\n`;
  html += `      <div class="message-body-area">\n`;
  if (authorChanged) {
    html += `        <div class="message-meta"><span class="message-author">${escapeHtml(author)}</span>${message.timestamp ? " · " + escapeHtml(message.timestamp) : ""}</div>\n`;
  }
  html += `        <div class="message-bubble">${message.contentHtml || "<em>Empty message</em>"}</div>\n`;
  html += `      </div>\n`;
  html += `    </div>\n`;

  return html;
}

async function writeHtmlFromExportSession(filePath, exportSession) {
  const stream = fs.createWriteStream(filePath, { encoding: "utf-8" });
  const state = {
    currentAuthor: null,
    hasOpenGroup: false,
    hasOpenedAnyGroup: false,
    authorColors: new Map(),
  };

  await writeToStream(
    stream,
    buildHtmlDocumentPrefix(exportSession.totalUniqueMessages),
  );

  if (exportSession.totalUniqueMessages === 0) {
    await writeToStream(
      stream,
      '<p style="padding:24px;color:#999;text-align:center;">No messages found.</p>\n',
    );
  } else {
    for (const chunkFile of getOrderedChunkFiles(exportSession)) {
      const messages = JSON.parse(fs.readFileSync(chunkFile.path, "utf-8"));
      for (const message of messages) {
        await writeToStream(stream, renderMessageHtml(message, state));
      }
    }
    if (state.hasOpenGroup) {
      await writeToStream(stream, "  </div>\n");
    }
  }

  await writeToStream(stream, buildHtmlDocumentSuffix());
  await new Promise((resolve, reject) => {
    stream.end((error) => (error ? reject(error) : resolve()));
  });
}

async function writeJsonFromExportSession(filePath, exportSession) {
  const stream = fs.createWriteStream(filePath, { encoding: "utf-8" });
  await writeToStream(stream, "[\n");

  let isFirst = true;
  for (const chunkFile of getOrderedChunkFiles(exportSession)) {
    const messages = JSON.parse(fs.readFileSync(chunkFile.path, "utf-8"));
    for (const message of messages) {
      const prefix = isFirst ? "" : ",\n";
      isFirst = false;
      await writeToStream(
        stream,
        `${prefix}${JSON.stringify(message, null, 2).replace(/^/gm, "  ")}`,
      );
    }
  }

  await writeToStream(stream, "\n]\n");
  await new Promise((resolve, reject) => {
    stream.end((error) => (error ? reject(error) : resolve()));
  });
}

// ──────────────────────────────────────────────
// Generate the HTML file
// ──────────────────────────────────────────────
async function writeHtml(filePath, messages) {
  const escapedHtml = escapeHtmlForAttr(
    messages.map((m) => m.contentHtml).join("\n"),
  );

  const html = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Teams Chat Export</title>
<style>
  /* ── Reset & base ─────────────────────────── */
  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

  body {
    font-family: "Segoe UI", "SegoeUI", "Helvetica Neue", Helvetica, Arial, sans-serif;
    background: #f3f3f3;
    color: #1a1a1a;
    line-height: 1.5;
    padding: 24px 16px;
  }

  /* ── Container ────────────────────────────── */
  .chat-container {
    max-width: 900px;
    margin: 0 auto;
    background: #ffffff;
    border-radius: 12px;
    box-shadow: 0 2px 12px rgba(0, 0, 0, 0.08);
    overflow: hidden;
  }

  /* ── Header ───────────────────────────────── */
  .chat-header {
    background: linear-gradient(135deg, #5b4cc4, #7c6dd4);
    color: #fff;
    padding: 24px 32px;
  }
  .chat-header h1 {
    font-size: 22px;
    font-weight: 600;
    margin-bottom: 4px;
  }
  .chat-header p {
    font-size: 13px;
    opacity: 0.85;
  }

  /* ── Message list ─────────────────────────── */
  .message-list {
    padding: 16px 24px 32px;
  }

  /* ── Message group (consecutive same author) ── */
  .message-group {
    margin-bottom: 4px;
  }
  .message-group + .message-group.group-separated {
    margin-top: 16px;
  }

  /* ── Single message ───────────────────────── */
  .message {
    display: flex;
    gap: 10px;
    padding: 8px 12px;
    border-radius: 8px;
    transition: background 0.15s;
  }
  .message:hover {
    background: #f7f7f8;
  }

  /* ── Avatar placeholder ───────────────────── */
  .avatar {
    flex-shrink: 0;
    width: 36px;
    height: 36px;
    border-radius: 50%;
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 15px;
    font-weight: 600;
    color: #fff;
    margin-top: 2px;
  }
  .avatar.hidden {
    visibility: hidden;
  }

  /* ── Message body area ────────────────────── */
  .message-body-area {
    flex: 1;
    min-width: 0;
  }

  .message-meta {
    font-size: 12px;
    color: #666;
    margin-bottom: 2px;
  }
  .message-author {
    font-weight: 600;
    color: #333;
  }

  .message-bubble {
    display: inline-block;
    background: #fff;
    border: 1px solid #e5e5e5;
    border-radius: 8px;
    padding: 10px 14px;
    box-shadow: 0 1px 3px rgba(0, 0, 0, 0.04);
    word-wrap: break-word;
    overflow-wrap: break-word;
  }

  .message-bubble a {
    color: #3b5bdb;
    text-decoration: none;
  }
  .message-bubble a:hover {
    text-decoration: underline;
  }

  /* ── System / deleted message ─────────────── */
  .message.system .message-bubble {
    background: #fef9f0;
    border-color: #fde68a;
    font-style: italic;
    color: #92400e;
  }

  /* ── Footer ───────────────────────────────── */
  .chat-footer {
    text-align: center;
    padding: 16px;
    font-size: 12px;
    color: #999;
    border-top: 1px solid #eee;
  }
</style>
</head>
<body>

<div class="chat-container">

  <!-- Header -->
  <div class="chat-header">
    <h1>${escapeHtml(CONFIG.chatName)}</h1>
    <p>Teams Chat Export · ${messages.length} messages</p>
  </div>

  <!-- Messages -->
  <div class="message-list">
${generateMessageGroups(messages)}
  </div>

  <!-- Footer -->
  <div class="chat-footer">
    Exported on ${new Date().toISOString().split("T")[0]} · Teams Chat Exporter
  </div>

</div>

</body>
</html>`;

  fs.writeFileSync(filePath, html, "utf-8");
}

// ──────────────────────────────────────────────
// Generate grouped message HTML
// ──────────────────────────────────────────────
function generateMessageGroups(messages) {
  if (messages.length === 0) {
    return '<p style="padding:24px;color:#999;text-align:center;">No messages found.</p>';
  }

  const avatarColors = [
    "#5b4cc4",
    "#e86341",
    "#0078d4",
    "#00b7c3",
    "#6bb500",
    "#e3008c",
    "#8764b8",
    "#ca5010",
    "#0054a6",
    "#8764b8",
  ];

  let html = "";
  let currentAuthor = null;
  let isFirstInGroup = true;

  // Assign stable colors per author.
  const authorColors = new Map();
  messages.forEach((m) => {
    if (!authorColors.has(m.author)) {
      const color = avatarColors[authorColors.size % avatarColors.length];
      authorColors.set(m.author, color);
    }
  });

  for (const msg of messages) {
    const authorChanged = msg.author !== currentAuthor;
    const isSystem =
      msg.author.toLowerCase() === "teams" ||
      msg.author.toLowerCase() === "bot" ||
      msg.author.toLowerCase() === "system";

    if (authorChanged) {
      if (!isFirstInGroup) {
        html += "  </div>\n"; // close previous group
      }
      if (!isFirstInGroup) {
        html += '  <div class="message-group group-separated">\n';
      } else {
        html += '  <div class="message-group">\n';
      }
      currentAuthor = msg.author;
      isFirstInGroup = true;
    } else {
      if (!isFirstInGroup) {
        html += "\n";
      }
    }

    const initial = (msg.author || "?")[0].toUpperCase();
    const color = authorColors.get(msg.author) || "#5b4cc4";
    const avatarClass = isFirstInGroup ? "" : "hidden";
    const systemClass = isSystem ? " system" : "";

    html += `    <div class="message${systemClass}">\n`;
    html += `      <div class="avatar ${avatarClass}" style="background:${color}">${initial}</div>\n`;
    html += `      <div class="message-body-area">\n`;

    if (isFirstInGroup) {
      html += `        <div class="message-meta"><span class="message-author">${escapeHtml(
        msg.author,
      )}</span>${msg.timestamp ? " · " + escapeHtml(msg.timestamp) : ""}</div>\n`;
    }

    html += `        <div class="message-bubble">${msg.contentHtml || "<em>Empty message</em>"}</div>\n`;
    html += `      </div>\n`;
    html += `    </div>\n`;

    isFirstInGroup = false;
  }

  html += "  </div>\n"; // close last group

  return html;
}

// ──────────────────────────────────────────────
// HTML escaping helpers
// ──────────────────────────────────────────────
function escapeHtml(str) {
  if (!str) return "";
  return str
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function escapeHtmlForAttr(str) {
  if (!str) return "";
  return str
    .replace(/&/g, "&amp;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}
