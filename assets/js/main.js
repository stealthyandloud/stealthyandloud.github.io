/*
 * Loads the notes from content.md (the file named in data-src on #content),
 * converts the Markdown to HTML with marked, then adds:
 * - callouts from GitHub-style alerts (> [!NOTE], [!TIP], [!IMPORTANT], [!WARNING], [!CAUTION])
 * - numbered-step styling for top-level numbered lists
 * - labels and copy buttons for code blocks
 * - a table of contents built from the h2/h3 headings
 */
(() => {
  "use strict";

  const content = document.getElementById("content");
  if (!content) return;

  const source = content.dataset.src || "content.md";
  const header = document.querySelector(".site-header");
  const siteTitle = document.querySelector(".site-title");
  const toc = document.getElementById("toc");
  const tocList = toc?.querySelector(".toc__list");
  const navToggle = document.querySelector(".nav-toggle");
  const footer = document.querySelector(".site-footer");

  const escapeHtml = (value) => String(value).replace(/[&<>"']/g, (char) => `&#${char.charCodeAt(0)};`);

  /* Markdown ---------------------------------------------------------------- */

  const setUpMarked = () => {
    marked.use({
      renderer: {
        // ```bash title="Label"  ->  <pre data-title="Label"><code class="language-bash">
        code({ text, lang }) {
          const info = (lang || "").trim();
          const language = /^[^\s=]+(?=\s|$)/.exec(info)?.[0];
          const title = /\btitle=(["'])(.*?)\1/.exec(info)?.[2];
          const titleAttr = title ? ` data-title="${escapeHtml(title)}"` : "";
          const classAttr = language ? ` class="language-${escapeHtml(language)}"` : "";
          return `<pre${titleAttr}><code${classAttr}>${escapeHtml(text)}</code></pre>\n`;
        },
      },
    });
  };

  /* Callouts ---------------------------------------------------------------- */

  const CALLOUT_TITLES = new Map([
    ["note", "Note"],
    ["tip", "Tip"],
    ["important", "Important"],
    ["warning", "Warning"],
    ["caution", "Caution"],
  ]);

  const addCallouts = () => {
    for (const quote of content.querySelectorAll("blockquote")) {
      const first = quote.firstElementChild;
      const marker = first?.tagName === "P" ? first.firstChild : null;
      const match = marker?.nodeType === Node.TEXT_NODE ? /^\s*\[!(\w+)\]\s*/.exec(marker.data) : null;
      const type = match?.[1].toLowerCase();
      if (!CALLOUT_TITLES.has(type)) continue;

      marker.data = marker.data.slice(match[0].length);
      if (!first.textContent.trim() && !first.children.length) first.remove();

      const callout = document.createElement("aside");
      callout.className = `callout callout--${type}`;
      const title = document.createElement("p");
      title.className = "callout__title";
      title.textContent = CALLOUT_TITLES.get(type);
      callout.append(title, ...quote.childNodes);
      quote.replaceWith(callout);
    }
  };

  /* Steps and tables -------------------------------------------------------- */

  const addSteps = () => {
    for (const list of content.querySelectorAll("ol")) {
      if (list.parentElement.closest("li, .callout")) continue;
      list.classList.add("steps");
      if (list.start > 1) list.style.counterReset = `step ${list.start - 1}`;
    }
  };

  const addTableWrappers = () => {
    for (const table of content.querySelectorAll("table")) {
      const wrapper = document.createElement("div");
      wrapper.className = "table-wrap";
      table.before(wrapper);
      wrapper.append(table);
    }
  };

  /* Code blocks ------------------------------------------------------------- */

  const ICON_COPY =
    '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>';
  const ICON_CHECK = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M20 6 9 17l-5-5"/></svg>';

  const buttonContent = {
    idle: `${ICON_COPY}<span>Copy</span>`,
    copied: `${ICON_CHECK}<span>Copied!</span>`,
    failed: `${ICON_COPY}<span>Copy failed</span>`,
  };

  const addCodeBlockHeaders = () => {
    for (const pre of content.querySelectorAll("pre")) {
      const code = pre.querySelector("code") ?? pre;
      const language = [...code.classList]
        .find((name) => name.startsWith("language-"))
        ?.slice("language-".length);

      const label = document.createElement("span");
      label.className = "code-block__label";
      label.textContent = pre.dataset.title ?? language ?? "";

      const button = document.createElement("button");
      button.type = "button";
      button.className = "copy-btn";
      button.innerHTML = buttonContent.idle;

      const bar = document.createElement("div");
      bar.className = "code-block__header";
      bar.append(label, button);

      const block = document.createElement("div");
      block.className = "code-block";
      pre.before(block);
      block.append(bar, pre);
      pre.tabIndex = 0;
    }
  };

  // Fallback for browsers/contexts without the async Clipboard API.
  const legacyCopy = (text) => {
    const focused = document.activeElement;
    const textarea = document.createElement("textarea");
    textarea.value = text;
    textarea.setAttribute("readonly", "");
    textarea.style.cssText = "position:fixed;top:0;left:0;opacity:0";
    document.body.append(textarea);
    textarea.select();
    const copied = document.execCommand("copy");
    textarea.remove();
    focused?.focus();
    if (!copied) throw new Error("Copy command was rejected");
  };

  const copyText = async (text) => {
    try {
      await navigator.clipboard.writeText(text);
    } catch {
      legacyCopy(text);
    }
  };

  const resetTimers = new WeakMap();

  content.addEventListener("click", async (event) => {
    const button = event.target.closest(".copy-btn");
    if (!button) return;

    const pre = button.closest(".code-block").querySelector("pre");
    let state = "copied";
    try {
      await copyText(pre.textContent);
    } catch {
      state = "failed";
    }

    button.innerHTML = buttonContent[state];
    button.classList.toggle("is-copied", state === "copied");
    button.classList.toggle("is-failed", state === "failed");

    clearTimeout(resetTimers.get(button));
    resetTimers.set(
      button,
      setTimeout(() => {
        button.innerHTML = buttonContent.idle;
        button.classList.remove("is-copied", "is-failed");
      }, 2000)
    );
  });

  /* Headings & table of contents ------------------------------------------ */

  const slugify = (text) =>
    text
      .normalize("NFKD")
      .replace(/[\u0300-\u036f]/g, "")
      .toLowerCase()
      .replace(/[^\p{L}\p{N}]+/gu, "-")
      .replace(/^-+|-+$/g, "");

  let headings = [];
  const tocLinks = new Map();
  let activeLink = null;
  let frame = 0;

  const updateActiveLink = () => {
    frame = 0;
    const offset = (header?.offsetHeight ?? 0) + 24;
    const atBottom =
      window.scrollY > 0 &&
      Math.ceil(window.scrollY + window.innerHeight) >= document.documentElement.scrollHeight;

    let current = atBottom ? headings[headings.length - 1] : null;
    if (!current) {
      for (const heading of headings) {
        if (heading.getBoundingClientRect().top > offset) break;
        current = heading;
      }
    }

    const link = tocLinks.get(current) ?? null;
    if (link === activeLink) return;
    activeLink?.classList.remove("is-active");
    link?.classList.add("is-active");
    activeLink = link;
  };

  const scheduleUpdate = () => {
    if (!frame) frame = requestAnimationFrame(updateActiveLink);
  };

  const buildToc = () => {
    headings = [...content.querySelectorAll("h2, h3")];
    let parentItem = null;

    for (const heading of headings) {
      const title = heading.textContent.trim();

      if (!heading.id) {
        const base = slugify(title) || "section";
        let id = base;
        for (let n = 2; document.getElementById(id); n++) id = `${base}-${n}`;
        heading.id = id;
      }

      const anchor = document.createElement("a");
      anchor.className = "heading-anchor";
      anchor.href = `#${heading.id}`;
      anchor.textContent = "#";
      anchor.tabIndex = -1;
      anchor.setAttribute("aria-hidden", "true");
      heading.append(anchor);

      if (!tocList) continue;

      const item = document.createElement("li");
      const link = document.createElement("a");
      link.href = `#${heading.id}`;
      link.textContent = title;
      item.append(link);
      tocLinks.set(heading, link);

      if (heading.tagName === "H3" && parentItem) {
        const sublist = parentItem.querySelector("ul") ?? parentItem.appendChild(document.createElement("ul"));
        sublist.append(item);
      } else {
        tocList.append(item);
        if (heading.tagName === "H2") parentItem = item;
      }
    }

    if (!tocLinks.size) {
      if (toc) toc.hidden = true;
      if (navToggle) navToggle.hidden = true;
      return;
    }

    window.addEventListener("scroll", scheduleUpdate, { passive: true });
    window.addEventListener("resize", scheduleUpdate);
    updateActiveLink();
  };

  /* Mobile table of contents ----------------------------------------------- */

  if (toc && navToggle) {
    const setNavOpen = (open) => {
      toc.classList.toggle("is-open", open);
      navToggle.setAttribute("aria-expanded", String(open));
    };

    navToggle.addEventListener("click", () => setNavOpen(!toc.classList.contains("is-open")));
    toc.addEventListener("click", (event) => {
      if (event.target.closest("a")) setNavOpen(false);
    });
    document.addEventListener("keydown", (event) => {
      if (event.key === "Escape") setNavOpen(false);
    });
  }

  /* Page title, footer and messages ------------------------------------------ */

  const updatePageTitle = () => {
    const page = content.querySelector("h1")?.textContent.trim();
    const site = siteTitle?.textContent.trim();
    if (page) document.title = site && site !== page ? `${page} — ${site}` : page;
  };

  const showLastUpdated = (lastModified) => {
    const time = footer?.querySelector("time");
    const date = lastModified ? new Date(lastModified) : null;
    if (!time || !date || Number.isNaN(date.getTime())) return;
    time.dateTime = date.toISOString();
    time.textContent = date.toLocaleDateString(undefined, { day: "numeric", month: "long", year: "numeric" });
    footer.hidden = false;
  };

  const showMessage = (title, html) => {
    content.innerHTML = `<div class="page-message"><h1>${title}</h1><p>${html}</p></div>`;
    if (toc) toc.hidden = true;
    if (navToggle) navToggle.hidden = true;
  };

  // The content arrives after the browser has tried to jump to #section, so jump again.
  const scrollToHash = () => {
    if (!location.hash) return;
    let target = null;
    try {
      target = document.getElementById(decodeURIComponent(location.hash.slice(1)));
    } catch {
      return;
    }
    target?.scrollIntoView({ behavior: "instant" });
  };

  /* Load and render --------------------------------------------------------- */

  const render = async () => {
    if (location.protocol === "file:") {
      showMessage(
        "Open the local preview",
        `Browsers don't let a page opened straight from disk load <code>${escapeHtml(source)}</code>. ` +
          "Double-click <strong>preview.cmd</strong> in the project folder to view the notes locally."
      );
      return;
    }

    if (typeof marked === "undefined") {
      showMessage("Couldn't load the Markdown library", "Check that <code>assets/js/vendor/marked.umd.js</code> exists.");
      return;
    }

    let response;
    try {
      response = await fetch(source, { cache: "no-cache" });
      if (!response.ok) throw new Error(`${response.status} ${response.statusText}`.trim());
      setUpMarked();
      content.innerHTML = marked.parse(await response.text());
    } catch (error) {
      showMessage(`Couldn't load ${escapeHtml(source)}`, escapeHtml(error.message || error));
      return;
    }

    addCallouts();
    addSteps();
    addTableWrappers();
    addCodeBlockHeaders();
    buildToc();
    updatePageTitle();
    showLastUpdated(response.headers.get("Last-Modified"));
    scrollToHash();
  };

  render();
})();
