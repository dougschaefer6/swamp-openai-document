import { z } from "npm:zod@4.3.6";
import { OoxmlZip } from "./_ooxml.ts";
// PDF rendering uses Deno.Command to invoke headless Chromium

/**
 * Best-effort copy of a generated artifact to an optional local directory for
 * convenience (e.g. a host's Downloads folder). The destination is read from
 * the SWAMP_OUTPUT_COPY_DIR environment variable; when unset or unreachable
 * the copy is silently skipped. No machine- or user-specific path is baked
 * into the extension.
 */
async function maybeCopyToOutputDir(
  srcPath: string,
  destFileName: string,
): Promise<void> {
  const dir = Deno.env.get("SWAMP_OUTPUT_COPY_DIR");
  if (!dir) return;
  try {
    await Deno.stat(dir);
    await Deno.copyFile(srcPath, `${dir}/${destFileName}`);
  } catch {
    // Output copy dir not accessible — skip.
  }
}

// ============================================================================
// Text extraction helpers (shared by analyze, enhance, generate)
// ============================================================================

function extractOoxmlText(xml: string, tag: string): string[] {
  const results: string[] = [];
  const re = new RegExp(`<${tag}(?:\\s[^>]*)?>([^<]*)</${tag}>`, "g");
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml)) !== null) {
    if (m[1].trim()) results.push(m[1]);
  }
  return results;
}

/** Decode the five predefined XML entities and numeric character references. */
export function decodeXmlText(s: string): string {
  return s.replace(
    /&(?:#x([0-9a-fA-F]+)|#([0-9]+)|(amp|lt|gt|quot|apos));/g,
    (_m, hex: string, dec: string, named: string) => {
      if (hex) return String.fromCodePoint(parseInt(hex, 16));
      if (dec) return String.fromCodePoint(parseInt(dec, 10));
      return { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" }[
        named as "amp"
      ];
    },
  );
}

/**
 * Escape text for an XML text node or attribute value. `&`, `<` and `>` are
 * always escaped; quotes are escaped too so the result is also safe inside a
 * quoted attribute.
 */
export function escapeXmlText(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

/**
 * Replace the whole text of `<tag>` runs whose decoded text equals a key of
 * `reps` with the XML-escaped replacement. Comparison is on decoded text, so a
 * model that echoes either `AT&T` or `AT&amp;T` still matches the run, and the
 * replacement is decoded then escaped once, so it is never double-escaped.
 * A replacer function is used so `$` in the replacement is always literal.
 * Returns the new XML and how many of the requested replacements matched at
 * least one run.
 */
export function replaceTextInXml(
  xml: string,
  tag: string,
  reps: Map<string, string>,
): { xml: string; applied: number } {
  const wanted = new Map<string, string>();
  for (const [orig, repl] of reps) {
    wanted.set(decodeXmlText(orig), escapeXmlText(decodeXmlText(repl)));
  }
  const matched = new Set<string>();
  const tagRe = tag.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const out = xml.replace(
    new RegExp(`(<${tagRe}(?:\\s[^>]*)?>)([^<]*)(</${tagRe}>)`, "g"),
    (whole: string, open: string, inner: string, close: string) => {
      const key = decodeXmlText(inner);
      const repl = wanted.get(key);
      if (repl === undefined) return whole;
      matched.add(key);
      return open + repl + close;
    },
  );
  return { xml: out, applied: matched.size };
}

// ============================================================================
// Document structure analysis
// ============================================================================

interface DocSection {
  heading: string;
  headingStyle: string;
  paragraphs: string[];
}

interface SlideContent {
  index: number;
  title: string;
  textBlocks: string[];
  speakerNotes: string;
  xmlPath: string;
  /** The notes part linked from the slide's .rels, when the slide has one. */
  notesPath?: string;
}

/**
 * Resolve a slide's notes part through `ppt/slides/_rels/slideN.xml.rels`,
 * which is how OOXML links notes to slides (the notes file number need not
 * match the slide's). A slide whose .rels part is absent falls back to the
 * conventional `ppt/notesSlides/notesSlideN.xml` of the same number.
 */
async function resolveNotesPath(
  zip: OoxmlZip,
  slideXmlPath: string,
): Promise<string | undefined> {
  const file = slideXmlPath.split("/").pop()!;
  const rels = await zip.file(`ppt/slides/_rels/${file}.rels`)?.async(
    "string",
  );
  if (rels === undefined) {
    const n = file.match(/slide(\d+)\.xml$/)?.[1];
    const guess = `ppt/notesSlides/notesSlide${n}.xml`;
    return zip.file(guess) ? guess : undefined;
  }
  for (const m of rels.matchAll(/<Relationship\b[^>]*\/?>/g)) {
    const tag = m[0];
    if (!/\bType="[^"]*\/notesSlide"/.test(tag)) continue;
    const target = tag.match(/\bTarget="([^"]+)"/)?.[1];
    if (!target) continue;
    // Targets are relative to ppt/slides/ (or absolute from the package root).
    const parts = target.startsWith("/")
      ? target.slice(1).split("/")
      : ["ppt", "slides", ...target.split("/")];
    const out: string[] = [];
    for (const part of parts) {
      if (part === "..") out.pop();
      else if (part !== "." && part !== "") out.push(part);
    }
    const path = out.join("/");
    return zip.file(path) ? path : undefined;
  }
  return undefined;
}

const PARA_RE = /<a:p(?:\s[^>]*)?>[\s\S]*?<\/a:p>/g;

/**
 * The text body of a notes slide's body placeholder (`p:ph type="body"`), as
 * the offsets of its `<p:txBody>` contents, or undefined when there is none.
 * The slide-image and slide-number placeholders are never touched.
 */
function notesBodyRange(
  notesXml: string,
): { start: number; end: number } | undefined {
  for (const m of notesXml.matchAll(/<p:sp\b[\s\S]*?<\/p:sp>/g)) {
    if (!/<p:ph\b[^>]*\btype="body"/.test(m[0])) continue;
    const open = m[0].search(/<p:txBody\b[^>]*>/);
    const close = m[0].lastIndexOf("</p:txBody>");
    if (open < 0 || close < 0) return undefined;
    const openTag = m[0].slice(open).match(/^<p:txBody\b[^>]*>/)![0];
    return {
      start: m.index! + open + openTag.length,
      end: m.index! + close,
    };
  }
  return undefined;
}

/**
 * The visible text of one `<a:p>`: its runs in order, with `<a:br/>` as a
 * newline. Field text (`<a:fld>`, such as a slide number) is excluded.
 */
function paragraphText(para: string): string {
  let text = "";
  for (
    const m of para.matchAll(
      /<a:r(?:\s[^>]*)?>[\s\S]*?<\/a:r>|<a:br\b[^>]*\/>/g,
    )
  ) {
    if (m[0].startsWith("<a:br")) {
      text += "\n";
      continue;
    }
    for (const t of m[0].matchAll(/<a:t(?:\s[^>]*)?>([^<]*)<\/a:t>/g)) {
      text += decodeXmlText(t[1]);
    }
  }
  return text;
}

/**
 * Speaker-notes text of a notes slide: the body placeholder's paragraphs
 * joined with newlines, runs concatenated, field text excluded. Without a body
 * placeholder every paragraph in the part is read.
 */
export function notesText(notesXml: string): string {
  const range = notesBodyRange(notesXml);
  const scope = range ? notesXml.slice(range.start, range.end) : notesXml;
  return [...scope.matchAll(PARA_RE)].map((m) => paragraphText(m[0]))
    .join("\n").trim();
}

function firstMatch(xml: string, re: RegExp): string {
  return xml.match(re)?.[0] ?? "";
}

/** Rebuild `template` paragraph with `text`, keeping its pPr, first-run rPr and endParaRPr. */
function rewriteParagraph(template: string, text: string): string {
  const openTag = template.match(/^<a:p(?:\s[^>]*)?>/)![0];
  const pPr = firstMatch(
    template,
    /<a:pPr\b[^>]*\/>|<a:pPr\b[^>]*>[\s\S]*?<\/a:pPr>/,
  );
  const firstRun = firstMatch(template, /<a:r(?:\s[^>]*)?>[\s\S]*?<\/a:r>/);
  const rPr = firstMatch(
    firstRun,
    /<a:rPr\b[^>]*\/>|<a:rPr\b[^>]*>[\s\S]*?<\/a:rPr>/,
  );
  const endPara = firstMatch(
    template,
    /<a:endParaRPr\b[^>]*\/>|<a:endParaRPr\b[^>]*>[\s\S]*?<\/a:endParaRPr>/,
  );
  const run = text === ""
    ? ""
    : `<a:r>${rPr}<a:t>${escapeXmlText(text)}</a:t></a:r>`;
  return `${openTag}${pPr}${run}${endPara}</a:p>`;
}

/**
 * Replace the text of a notes slide's body placeholder with `notes`, one
 * paragraph per line. Existing paragraphs are reused in order as formatting
 * templates (paragraph properties and the first run's properties are kept;
 * extra runs and fields in rewritten paragraphs are dropped), surplus ones are
 * removed, and extra lines reuse the last paragraph's formatting. Returns
 * undefined when the part has no body placeholder with paragraphs.
 */
export function replaceNotesBody(
  notesXml: string,
  notes: string,
): string | undefined {
  const range = notesBodyRange(notesXml);
  if (!range) return undefined;
  const body = notesXml.slice(range.start, range.end);
  const paras = [...body.matchAll(PARA_RE)];
  if (paras.length === 0) return undefined;
  const first = paras[0].index!;
  const last = paras[paras.length - 1];
  const lastEnd = last.index! + last[0].length;
  const lines = notes.replace(/\r\n?/g, "\n").split("\n");
  const rebuilt = lines.map((line, i) =>
    rewriteParagraph(paras[Math.min(i, paras.length - 1)][0], line)
  ).join("");
  const newBody = body.slice(0, first) + rebuilt + body.slice(lastEnd);
  return notesXml.slice(0, range.start) + newBody + notesXml.slice(range.end);
}

function analyzeDocxStructure(docXml: string): {
  sections: DocSection[];
  allText: { index: number; text: string }[];
} {
  const sections: DocSection[] = [];
  const allText: { index: number; text: string }[] = [];
  const paraRe = /<w:p[ >].*?<\/w:p>/gs;
  let m: RegExpExecArray | null;
  let paraIdx = 0;
  let current: DocSection = {
    heading: "(start)",
    headingStyle: "none",
    paragraphs: [],
  };

  while ((m = paraRe.exec(docXml)) !== null) {
    const para = m[0];
    const texts = extractOoxmlText(para, "w:t");
    const combined = texts.join("").trim();
    const styleMatch = para.match(/<w:pStyle\s+w:val="([^"]*)"/);
    const style = styleMatch?.[1] ?? "";
    const isHeading = /^Heading\d/.test(style) || style === "Title";

    if (combined) allText.push({ index: paraIdx, text: combined });

    if (isHeading && combined) {
      if (current.heading !== "(start)" || current.paragraphs.length > 0) {
        sections.push(current);
      }
      current = { heading: combined, headingStyle: style, paragraphs: [] };
    } else if (combined) {
      current.paragraphs.push(combined);
    }
    paraIdx++;
  }
  sections.push(current);
  return { sections, allText };
}

async function parsePptx(zip: OoxmlZip) {
  const slides: SlideContent[] = [];
  const slideFiles = Object.keys(zip.files)
    .filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f))
    .sort((a, b) =>
      parseInt(a.match(/slide(\d+)/)?.[1] ?? "0") -
      parseInt(b.match(/slide(\d+)/)?.[1] ?? "0")
    );

  for (let i = 0; i < slideFiles.length; i++) {
    const xmlPath = slideFiles[i];
    const xml = await zip.file(xmlPath)?.async("string");
    if (!xml) continue;
    const texts = extractOoxmlText(xml, "a:t");
    let speakerNotes = "";
    const notesPath = await resolveNotesPath(zip, xmlPath);
    const notesXml = notesPath
      ? await zip.file(notesPath)?.async("string")
      : undefined;
    if (notesXml) speakerNotes = notesText(notesXml);
    slides.push({
      index: i + 1,
      title: texts[0] ?? "",
      textBlocks: texts.slice(1),
      speakerNotes,
      xmlPath,
      ...(notesPath && { notesPath }),
    });
  }
  return {
    slides,
    metadata: { format: "pptx", slideCount: String(slideFiles.length) },
  };
}

// ============================================================================
// OpenAI chat completions
// ============================================================================

/**
 * Default model for text rewriting (enhance, generate). `gpt-6-luna` is the
 * replacement OpenAI names for the GPT-4o/4.1 family it removes from the API
 * on 2027-01-14.
 */
export const DEFAULT_TEXT_MODEL = "gpt-6-luna";

/**
 * Default model for HTML/CSS layout and vision work (design, compose,
 * webpageDesign, reviewDeck), where layout quality matters more than the
 * per-token price.
 */
export const DEFAULT_DESIGN_MODEL = "gpt-6.1-terra";

/**
 * Model ID argument shared by every method that calls OpenAI. Any current
 * chat-completions model ID is accepted; the method checks it against
 * `GET /v1/models/{id}` before spending tokens.
 */
const ModelIdSchema = z.string().regex(/^[A-Za-z0-9][A-Za-z0-9._:-]{0,127}$/, {
  message: "model must be an OpenAI model ID such as gpt-6-luna",
});

/** Describe a model argument, naming its default and the suggested IDs. */
function modelArg(defaultModel: string) {
  return ModelIdSchema.default(defaultModel).describe(
    `OpenAI chat-completions model ID. Defaults to ${defaultModel}. Suggested: gpt-6-luna (cheapest), gpt-6.1-terra (visual reasoning), gpt-6.2-sol (balanced), gpt-6.3-astra (flagship). Run listModels to see every ID the key can use and any announced shutdown_date.`,
  );
}

/**
 * Legacy chat models that still take `temperature`. Newer reasoning-capable
 * families (gpt-5 and later, o-series) reject a non-default temperature, so it
 * is only sent to these.
 */
export function isLegacyChatModel(model: string): boolean {
  return /^(gpt-4|gpt-3\.5|chatgpt-4o)/.test(model);
}

/**
 * Extra completion budget for reasoning-capable models, whose
 * `max_completion_tokens` covers hidden reasoning tokens as well as the
 * visible output a method asks for.
 */
export const REASONING_HEADROOM_TOKENS = 8_000;

/**
 * Build a chat-completions request body. Uses `max_completion_tokens` (the
 * deprecated `max_tokens` is rejected by reasoning models), adds reasoning
 * headroom for non-legacy models, and only sends `temperature` to legacy ones.
 */
export function chatRequestBody(
  model: string,
  messages: unknown[],
  temperature: number,
  maxTokens?: number,
): Record<string, unknown> {
  const legacy = isLegacyChatModel(model);
  const body: Record<string, unknown> = { model, messages };
  if (legacy) body.temperature = temperature;
  if (maxTokens) {
    body.max_completion_tokens = legacy
      ? maxTokens
      : maxTokens + REASONING_HEADROOM_TOKENS;
  }
  return body;
}

/**
 * Pull the assistant text from a chat-completions response, failing with an
 * actionable message when the model stopped on the token cap before writing
 * anything (a reasoning model can spend its whole budget thinking).
 */
export function completionText(
  result: {
    choices?: Array<
      { finish_reason?: string; message?: { content?: string | null } }
    >;
  },
  model: string,
): string {
  const choice = result.choices?.[0];
  const content = choice?.message?.content ?? "";
  if (!content) {
    throw new Error(
      choice?.finish_reason === "length"
        ? `OpenAI model ${model} used its whole token budget before producing output; choose a less reasoning-heavy model or shorten the input`
        : `OpenAI model ${model} returned an empty completion (finish_reason: ${
          choice?.finish_reason ?? "none"
        })`,
    );
  }
  return content;
}

/** The subset of `GET /v1/models/{id}` the model check reads. */
interface OpenAIModelInfo {
  id: string;
  created?: number;
  owned_by?: string;
  shutdown_date?: string | null;
}

/**
 * Check a model ID before any tokens are spent. Fails when OpenAI does not
 * know the ID, or when its `shutdown_date` has passed; returns a warning
 * string when a shutdown date is announced but still ahead, else null.
 */
export async function checkModel(
  apiKey: string,
  model: string,
  today: string = new Date().toISOString().slice(0, 10),
): Promise<string | null> {
  const res = await fetch(
    `https://api.openai.com/v1/models/${encodeURIComponent(model)}`,
    { headers: { Authorization: `Bearer ${apiKey}` } },
  );
  if (res.status === 404) {
    await res.body?.cancel();
    throw new Error(
      `OpenAI does not offer model "${model}" to this API key. Run listModels to see the available IDs.`,
    );
  }
  if (!res.ok) {
    throw new Error(
      `OpenAI model lookup for ${model} failed (${res.status}): ${await res
        .text()}`,
    );
  }
  const info = await res.json() as OpenAIModelInfo;
  const shutdown = info.shutdown_date;
  if (!shutdown) return null;
  if (shutdown <= today) {
    throw new Error(
      `OpenAI model ${model} was shut down on ${shutdown}. Pass a current model ID (for example ${DEFAULT_TEXT_MODEL}); run listModels to see what is available.`,
    );
  }
  return `OpenAI model ${model} shuts down on ${shutdown}; move to a current model before then (see https://developers.openai.com/api/docs/deprecations).`;
}

/** Run {@link checkModel} and log any announced-shutdown warning. */
async function ensureModel(
  apiKey: string,
  model: string,
  logger: { info: (msg: string, props?: Record<string, unknown>) => void },
): Promise<void> {
  const warning = await checkModel(apiKey, model);
  // Logged at info: swamp hides warn-level lines at default verbosity.
  if (warning) logger.info("WARNING: {warning}", { warning });
}

async function chatCompletion(
  apiKey: string,
  model: string,
  systemPrompt: string,
  userMessage: string,
  maxTokens?: number,
): Promise<string> {
  const body = chatRequestBody(
    model,
    [{ role: "system", content: systemPrompt }, {
      role: "user",
      content: userMessage,
    }],
    0.7,
    maxTokens,
  );

  const response = await fetch("https://api.openai.com/v1/chat/completions", {
    method: "POST",
    headers: {
      Authorization: `Bearer ${apiKey}`,
      "Content-Type": "application/json",
    },
    body: JSON.stringify(body),
  });
  if (!response.ok) {
    const err = await response.text();
    throw new Error(`OpenAI API error (${response.status}): ${err}`);
  }
  return completionText(await response.json(), model);
}

interface VisionImagePart {
  type: "image_url";
  image_url: { url: string; detail?: "low" | "high" | "auto" };
}

const IMAGE_EXT_RE = /\.(png|jpe?g|webp|gif)$/i;

// ============================================================================
// Headless browser resolution (Chromium / Chrome / Edge), WSL-aware
// ============================================================================

interface HeadlessBrowser {
  bin: string;
  label: string;
  /** Translate a Deno-visible path to one the browser process can access. */
  toBrowserPath: (localPath: string) => Promise<string>;
}

let cachedBrowser: HeadlessBrowser | undefined;

async function pathExists(p: string): Promise<boolean> {
  try {
    await Deno.stat(p);
    return true;
  } catch {
    return false;
  }
}

async function runningUnderWsl(): Promise<boolean> {
  if (Deno.env.get("WSL_DISTRO_NAME")) return true;
  try {
    return /microsoft/i.test(await Deno.readTextFile("/proc/version"));
  } catch {
    return false;
  }
}

/**
 * Resolve a headless browser for PDF/PNG rendering, cached per process.
 *
 * Resolution order: an explicit `SWAMP_CHROMIUM_BIN` override, then — when
 * running under WSL, where the Linux Chromium is frequently a broken snap that
 * hangs without a system DBus — a Windows Chrome or Edge reached through the
 * `/mnt/c` mount, then a native Linux `chromium-browser`. For a Windows
 * browser, file paths are translated with `wslpath -w` so the Windows process
 * can read and write WSL files over `\\wsl.localhost`.
 */
async function resolveBrowser(): Promise<HeadlessBrowser> {
  if (cachedBrowser) return cachedBrowser;
  const identity = (p: string): Promise<string> => Promise.resolve(p);

  const override = Deno.env.get("SWAMP_CHROMIUM_BIN");
  if (override) {
    cachedBrowser = { bin: override, label: override, toBrowserPath: identity };
    return cachedBrowser;
  }

  if (await runningUnderWsl()) {
    const windowsBrowsers = [
      "/mnt/c/Program Files/Google/Chrome/Application/chrome.exe",
      "/mnt/c/Program Files (x86)/Google/Chrome/Application/chrome.exe",
      "/mnt/c/Program Files (x86)/Microsoft/Edge/Application/msedge.exe",
      "/mnt/c/Program Files/Microsoft/Edge/Application/msedge.exe",
    ];
    for (const bin of windowsBrowsers) {
      if (await pathExists(bin)) {
        cachedBrowser = {
          bin,
          label: `${bin.split("/").pop()} (Windows browser via WSL)`,
          toBrowserPath: async (localPath: string): Promise<string> => {
            // swamp-quality-ignore deno-command: wslpath maps file paths for the Windows headless browser this method launches from WSL
            const out = await new Deno.Command("wslpath", {
              args: ["-w", localPath],
              stdout: "piped",
              stderr: "null",
            }).output();
            return new TextDecoder().decode(out.stdout).trim();
          },
        };
        return cachedBrowser;
      }
    }
  }

  cachedBrowser = {
    bin: "chromium-browser",
    label: "chromium-browser",
    toBrowserPath: identity,
  };
  return cachedBrowser;
}

/**
 * Chromium sandbox switches. The sandbox stays on by default, since the
 * browser loads arbitrary third-party pages (reference screenshots).
 * `--no-sandbox` is added only when the process runs as root (uid 0), where
 * Chromium refuses to start sandboxed, or when SWAMP_CHROMIUM_NO_SANDBOX is
 * `1`/`true` for hosts where the sandbox cannot start (some containers).
 */
export function chromiumSandboxFlags(): string[] {
  const optIn = (Deno.env.get("SWAMP_CHROMIUM_NO_SANDBOX") ?? "").toLowerCase();
  if (optIn === "1" || optIn === "true") return ["--no-sandbox"];
  let uid: number | null = null;
  try {
    uid = Deno.uid();
  } catch {
    // No permission to read the uid: treat as non-root.
  }
  return uid === 0 ? ["--no-sandbox"] : [];
}

/**
 * Invoke the resolved headless browser. `fileFlags` map a Chromium switch to a
 * Deno-visible path that is translated for the browser process; `input` is the
 * trailing URL or file argument (a file path is translated, a URL is not).
 */
async function runHeadless(
  fixedFlags: string[],
  fileFlags: { flag: string; path: string }[],
  input: { kind: "url"; value: string } | { kind: "file"; path: string },
  timeoutMs = 180_000,
): Promise<Deno.CommandStatus> {
  const browser = await resolveBrowser();
  const args = [...fixedFlags, ...chromiumSandboxFlags()];
  for (const f of fileFlags) {
    args.push(`--${f.flag}=${await browser.toBrowserPath(f.path)}`);
  }
  args.push(
    input.kind === "url"
      ? input.value
      : await browser.toBrowserPath(input.path),
  );
  // Discard stdio. A headless browser (notably Windows Chrome launched from
  // WSL) spawns child processes that inherit a piped stdout/stderr and keep it
  // open, so waiting on piped output would block forever even after the file is
  // written. With null stdio there is no pipe to wait on; success is verified
  // by the caller checking that the output file exists.
  // swamp-quality-ignore deno-command: launches the headless browser that renders PDFs and screenshots
  const child = new Deno.Command(browser.bin, {
    args,
    stdout: "null",
    stderr: "null",
  }).spawn();

  // Hard timeout as a second guard: if the browser ever hangs (a stuck render,
  // a snap-confinement stall, a wedged network fetch), kill it so the method
  // can never block — and re-lock its model — indefinitely.
  let timedOut = false;
  const timer = setTimeout(() => {
    timedOut = true;
    try {
      child.kill("SIGKILL");
    } catch { /* already exited */ }
  }, timeoutMs);
  try {
    const status = await child.status;
    if (timedOut) {
      throw new Error(
        `Headless browser (${browser.label}) timed out after ${timeoutMs}ms and was killed.`,
      );
    }
    return status;
  } finally {
    clearTimeout(timer);
  }
}

/**
 * Rasterize a web page to a PNG via headless Chromium and return it as a
 * base64 data URL. OpenAI vision can fetch a direct image URL but cannot
 * render an HTML page, so a page reference must be screenshotted first.
 * Captures the top 1440×2400 viewport — where nav, hero, and the first
 * sections carry the strongest brand cues — and waits up to 8s of virtual
 * time for fonts, CSS, and any client-side rendering to settle.
 */
async function screenshotPageToDataUrl(url: string): Promise<string> {
  const tmpPath = await Deno.makeTempFile({ suffix: ".png" });
  try {
    await runHeadless(
      [
        "--headless",
        "--disable-gpu",
        "--disable-software-rasterizer",
        "--hide-scrollbars",
        "--window-size=1440,2400",
        "--virtual-time-budget=8000",
      ],
      [{ flag: "screenshot", path: tmpPath }],
      { kind: "url", value: url },
    );
    let bytes: Uint8Array;
    try {
      bytes = await Deno.readFile(tmpPath);
    } catch {
      throw new Error(
        `Failed to screenshot reference URL ${url}: the headless browser produced no image. Ensure a Chromium, Chrome, or Edge browser is available, or set SWAMP_CHROMIUM_BIN.`,
      );
    }
    if (bytes.byteLength < 1000) {
      throw new Error(
        `Screenshot of reference URL ${url} was empty (${bytes.byteLength} bytes) — the page may not have rendered in time.`,
      );
    }
    let binary = "";
    for (let i = 0; i < bytes.byteLength; i++) {
      binary += String.fromCharCode(bytes[i]);
    }
    return `data:image/png;base64,${btoa(binary)}`;
  } finally {
    try {
      await Deno.remove(tmpPath);
    } catch { /* temp file already gone */ }
  }
}

async function loadImageAsDataUrl(pathOrUrl: string): Promise<string> {
  if (/^https?:\/\//i.test(pathOrUrl)) {
    // A direct image URL can be passed to OpenAI as-is; a page URL must be
    // rasterized to an image first because vision cannot render HTML.
    let pathname = pathOrUrl;
    try {
      pathname = new URL(pathOrUrl).pathname;
    } catch { /* malformed URL — fall back to testing the raw string */ }
    if (IMAGE_EXT_RE.test(pathname)) return pathOrUrl;
    return await screenshotPageToDataUrl(pathOrUrl);
  }
  const bytes = await Deno.readFile(pathOrUrl);
  const lower = pathOrUrl.toLowerCase();
  const mime = lower.endsWith(".png")
    ? "image/png"
    : lower.endsWith(".webp")
    ? "image/webp"
    : lower.endsWith(".gif")
    ? "image/gif"
    : "image/jpeg";
  let binary = "";
  for (let i = 0; i < bytes.byteLength; i++) {
    binary += String.fromCharCode(bytes[i]);
  }
  return `data:${mime};base64,${btoa(binary)}`;
}

async function chatCompletionVision(
  apiKey: string,
  model: string,
  systemPrompt: string,
  userText: string,
  imageRefs: string[],
  maxTokens?: number,
): Promise<string> {
  const imageParts: VisionImagePart[] = [];
  for (const ref of imageRefs) {
    imageParts.push({
      type: "image_url",
      image_url: { url: await loadImageAsDataUrl(ref), detail: "high" },
    });
  }

  const body = chatRequestBody(
    model,
    [
      { role: "system", content: systemPrompt },
      {
        role: "user",
        content: [{ type: "text", text: userText }, ...imageParts],
      },
    ],
    0.5,
    maxTokens,
  );

  const response = await fetch("https://api.openai.com/v1/chat/completions", {
    method: "POST",
    headers: {
      Authorization: `Bearer ${apiKey}`,
      "Content-Type": "application/json",
    },
    body: JSON.stringify(body),
  });
  if (!response.ok) {
    const err = await response.text();
    throw new Error(`OpenAI vision API error (${response.status}): ${err}`);
  }
  return completionText(await response.json(), model);
}

function stripJsonFences(s: string): string {
  return s
    .replace(/^```json\s*/i, "")
    .replace(/^```\s*/i, "")
    .replace(/```\s*$/i, "")
    .trim();
}

/** One text replacement a model proposes for a .docx run. */
const DocxReplacementSchema = z.object({
  original: z.string(),
  replacement: z.string(),
});

/** One text replacement a model proposes for a run on a numbered slide. */
const SlideReplacementSchema = DocxReplacementSchema.extend({
  slide: z.coerce.number().int(),
});

/** One slide of a compose plan. */
const ComposeSlidePlanSchema = z.object({
  slide: z.coerce.number().int(),
  replacements: z.array(DocxReplacementSchema).default([]),
  speakerNotes: z.string().nullish(),
});

/**
 * Parse a model's JSON reply and validate it against `schema`. A reply that is
 * not JSON, or not the expected shape, fails with an error naming the method
 * and quoting the start of the reply, instead of a bare SyntaxError/TypeError.
 */
export function parseModelJson<T extends z.ZodType>(
  method: string,
  raw: string,
  schema: T,
): z.infer<T> {
  const quote = JSON.stringify(raw.slice(0, 200));
  let parsed: unknown;
  try {
    parsed = JSON.parse(stripJsonFences(raw));
  } catch (e) {
    throw new Error(
      `${method}: the model did not return valid JSON (${
        (e as Error).message
      }). First 200 characters of its reply: ${quote}`,
    );
  }
  const r = schema.safeParse(parsed);
  if (!r.success) {
    const issues = r.error.issues.slice(0, 3).map((i) =>
      `${i.path.join(".") || "(root)"}: ${i.message}`
    ).join("; ");
    throw new Error(
      `${method}: the model's JSON is not the expected shape (${issues}). First 200 characters of its reply: ${quote}`,
    );
  }
  return r.data;
}

/**
 * Enforce the replacement accounting rule shared by enhance, generate and
 * compose: log how many requested replacements matched, and fail when some
 * were requested but none matched any text in the document, so a run never
 * reports success for an unchanged file.
 */
function checkReplacements(
  method: string,
  requested: number,
  applied: number,
  logger: { info: (msg: string, props?: Record<string, unknown>) => void },
): void {
  logger.info("{method}: applied {applied} of {requested} replacement(s)", {
    method,
    applied,
    requested,
  });
  if (requested > 0 && applied === 0) {
    throw new Error(
      `${method}: none of the ${requested} replacement(s) the model proposed matched text in the document, so nothing was changed and no file was written. The model must return "original" strings copied exactly from the document text.`,
    );
  }
  if (applied < requested) {
    logger.info(
      "WARNING: {method}: {missed} of {requested} replacement(s) matched no text and were skipped",
      { method, missed: requested - applied, requested },
    );
  }
}

/**
 * Reject a path that is not .docx or .pptx before any work is done; enhance
 * and generate edit OOXML packages and nothing else.
 */
function ooxmlFileType(method: string, path: string): "docx" | "pptx" {
  const lower = path.toLowerCase();
  if (lower.endsWith(".pptx")) return "pptx";
  if (lower.endsWith(".docx")) return "docx";
  throw new Error(
    `${method}: unsupported file type for ${path}; only .docx and .pptx are supported.`,
  );
}

function stripHtmlFences(s: string): string {
  return s
    .replace(/^```html\s*/i, "")
    .replace(/^```\s*/i, "")
    .replace(/```\s*$/i, "")
    .trim();
}

// ============================================================================
// Deck post-processing — fonts, local assets, print guards, preflight
// ============================================================================

const ASSET_MIME: Record<string, string> = {
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".webp": "image/webp",
  ".gif": "image/gif",
  ".svg": "image/svg+xml",
  ".woff2": "font/woff2",
  ".woff": "font/woff",
  ".ttf": "font/ttf",
  ".otf": "font/otf",
};

function extOf(p: string): string {
  const i = p.lastIndexOf(".");
  return i >= 0 ? p.slice(i).toLowerCase() : "";
}

/**
 * Chromium's print pipeline gives an <img> SVG whose root has a viewBox but
 * no width/height attributes a collapsed intrinsic size: the logo shows on
 * screen but shrinks to an empty chip in the PDF. Stamping the missing
 * dimensions from the viewBox makes the intrinsic size unambiguous. Only the
 * absent attributes are added — a duplicate attribute is an XML parse error
 * that would blank the whole image.
 */
function ensureSvgDimensions(svg: string): string {
  const root = svg.match(/<svg\b[^>]*>/i);
  if (!root) return svg;
  const tag = root[0];
  const hasW = /\bwidth\s*=/i.test(tag);
  const hasH = /\bheight\s*=/i.test(tag);
  if (hasW && hasH) return svg;
  const vb = tag.match(
    /viewBox\s*=\s*["']\s*[-+\d.eE]+[\s,]+[-+\d.eE]+[\s,]+([-+\d.eE]+)[\s,]+([-+\d.eE]+)\s*["']/i,
  );
  if (!vb) return svg;
  const add = (hasW ? "" : ` width="${vb[1]}"`) +
    (hasH ? "" : ` height="${vb[2]}"`);
  return svg.replace(tag, tag.replace(/<svg\b/i, `<svg${add}`));
}

async function fileToDataUrl(path: string): Promise<string> {
  const ext = extOf(path);
  let bytes = await Deno.readFile(path);
  if (ext === ".svg") {
    bytes = new TextEncoder().encode(
      ensureSvgDimensions(new TextDecoder().decode(bytes)),
    );
  }
  const mime = ASSET_MIME[ext] ?? "application/octet-stream";
  let binary = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return `data:${mime};base64,${btoa(binary)}`;
}

function intoHead(html: string, block: string): string {
  return html.includes("</head>")
    ? html.replace("</head>", `${block}\n</head>`)
    : `${block}\n${html}`;
}

/**
 * Embed local font files as @font-face data URIs after generation. The model
 * is only told the families exist: a 16k-token completion cannot carry real
 * font bytes and reliably hallucinates garbage base64 that truncates the
 * document, so font data must never round-trip through the model.
 */
async function injectFontFaces(
  html: string,
  fonts: { family: string; path: string; weight: number; style: string }[],
): Promise<string> {
  const faces: string[] = [];
  for (const f of fonts) {
    const ext = extOf(f.path);
    const fmt = ext === ".woff2"
      ? "woff2"
      : ext === ".woff"
      ? "woff"
      : ext === ".otf"
      ? "opentype"
      : "truetype";
    faces.push(
      `@font-face { font-family: '${f.family}'; font-style: ${f.style}; font-weight: ${f.weight}; src: url('${await fileToDataUrl(
        f.path,
      )}') format('${fmt}'); }`,
    );
  }
  return intoHead(
    html,
    `<style data-injected="fonts">\n${faces.join("\n")}\n</style>`,
  );
}

/** Absolute local file paths referenced by img/src, href, or CSS url(). */
function scanLocalAssetRefs(html: string): string[] {
  const refs = new Set<string>();
  for (
    const m of html.matchAll(
      /(?:src|href)="(\/[^"]+?\.(?:png|jpe?g|webp|gif|svg))"/gi,
    )
  ) refs.add(m[1]);
  for (
    const m of html.matchAll(
      /url\(\s*['"]?(\/[^'")]+?\.(?:png|jpe?g|webp|gif|svg|woff2?|ttf|otf))['"]?\s*\)/gi,
    )
  ) refs.add(m[1]);
  return [...refs];
}

async function inlineLocalAssetRefs(
  html: string,
  refs: string[],
): Promise<{ html: string; inlined: number }> {
  let inlined = 0;
  for (const ref of refs) {
    html = html.split(ref).join(await fileToDataUrl(ref));
    inlined++;
  }
  return { html, inlined };
}

/**
 * Print-safety guards for paginated decks. Chromium's print pipeline scales
 * the WHOLE document down whenever any element makes it wider than the page;
 * the scaled slides then drift across page boundaries and monolithic images
 * straddling a break are silently dropped from the PDF while rendering fine
 * on screen. Clamping the document width and clipping each slide makes that
 * failure mode impossible regardless of what the model generated.
 */
function injectDeckGuards(html: string, w: number, h: number): string {
  return intoHead(
    html,
    `<style data-injected="deck-guards">
html, body { width: ${w}px; margin: 0; padding: 0; }
section.slide { width: ${w}px; height: ${h}px; box-sizing: border-box; position: relative; z-index: 0; overflow: hidden; page-break-after: always; }
@page { size: ${w}px ${h}px; margin: 0; }
</style>`,
  );
}

/** Page count of a Chromium-generated PDF (its /Type /Page entries are not
 * object-stream-compressed). Returns undefined when the parse finds nothing. */
function pdfPageCount(bytes: Uint8Array): number | undefined {
  const text = new TextDecoder("latin1").decode(bytes);
  const n = (text.match(/\/Type\s*\/Page[^s]/g) ?? []).length;
  return n > 0 ? n : undefined;
}

const deckContractText = (w: number, h: number): string =>
  `DECK CONTRACT (hard rendering rules — follow exactly):
- Paginated ${w}x${h} deck. Every slide is <section class="slide"> at exactly ${w}x${h}px, box-sizing border-box, page-break-after: always.
- html and body must NOT set any viewport height (no 100vh, no height:${h}px) and must NOT set overflow: hidden. Only .slide is fixed-height; the document grows to contain every slide.
- Never emit base64 data of any kind, never use @import, never reference remote fonts or images. Reference local images with their absolute file paths in plain <img src> tags. Any fonts you were told about are embedded after generation.
- No element may extend past the ${w}px page width. Decorative shapes that bleed off a slide edge must have a class containing "decor", be position:absolute with z-index:-1, and rely on the slide clipping them.
- A row of four or more cards must be a 2x2 grid, never a single row. Logo rows wrap to a second row rather than shrinking logos below legibility.
- Keep every slide's content, including captions, at least 28px clear of the bottom edge so nothing collides with footers.`;

// ============================================================================
// Schema
// ============================================================================

const GlobalArgsSchema = z.object({
  apiKey: z
    .string()
    .meta({ sensitive: true })
    .describe("OpenAI API key. Use: ${{ vault.get('openai', 'api-key') }}"),
});

// ============================================================================
// Deck review (reviewDeck): layout lint, repetition, contact sheets, critique
// ============================================================================

export interface DeckReviewConfig {
  slideSelector: string;
  contentSelector: string;
  headlineSelector: string;
  footerSelector: string;
  excludeSelector: string;
  footerGap: number;
  alignTolerance: number;
}

interface DeckFinding {
  slide: number;
  check: string;
  severity: "error" | "warning" | "info";
  detail: string;
}

interface PageSlide {
  n: number;
  fingerprint: string;
  layout: string;
  text: string;
  headline: { top: number; left: number; lines: number } | null;
}

/**
 * In-page measurement script. Runs on window load (fonts embedded as data URIs
 * are resolved by then), measures every slide, and writes base64 JSON into a
 * data attribute that is read back from Chromium's --dump-dom output.
 */
export function deckMeasureScript(cfg: DeckReviewConfig): string {
  return `<script>(function(){var CFG=${JSON.stringify(cfg)};
function run(){var out={slides:[],findings:[]};
function F(n,check,sev,detail){out.findings.push({slide:n,check:check,severity:sev,detail:detail});}
function label(el){var t=(el.textContent||'').trim().replace(/\\s+/g,' ').slice(0,40);var c=(typeof el.className==='string'?el.className.split(' ')[0]:'');return el.tagName.toLowerCase()+(c?'.'+c:'')+(t?' "'+t+'"':'');}
function sig(el,d){var kids=[].slice.call(el.children).filter(function(k){return k.tagName!=='SCRIPT'&&k.tagName!=='STYLE'&&getComputedStyle(k).display!=='none';});var c=(typeof el.className==='string'?el.className.trim().split(/\\s+/)[0]:'');var me=el.tagName.toLowerCase()+(c?'.'+c:'');if(d<=0||!kids.length)return me;return me+'('+kids.map(function(k){return sig(k,d-1);}).join(',')+')';}
var slides=[].slice.call(document.querySelectorAll(CFG.slideSelector));
slides.forEach(function(sl,i){var n=i+1;var sr=sl.getBoundingClientRect();
 var content=sl.querySelector(CFG.contentSelector)||sl;var cr=content.getBoundingClientRect();
 var foot=CFG.footerSelector?sl.querySelector(CFG.footerSelector):null;var ft=foot?foot.getBoundingClientRect().top:sr.bottom;
 var h=sl.querySelector(CFG.headlineSelector);var head=null;
 if(h){var hr=h.getBoundingClientRect();var lh=parseFloat(getComputedStyle(h).lineHeight)||hr.height;head={top:Math.round(hr.top-sr.top),left:Math.round(hr.left-sr.left),lines:Math.max(1,Math.round(hr.height/lh))};}
 var clone=sl.cloneNode(true);[].slice.call(clone.querySelectorAll(CFG.excludeSelector+',script,style')).forEach(function(e){e.remove();});
 var text=(clone.textContent||'').replace(/\\s+/g,' ').trim();
 var ca=Math.max(1,cr.width*cr.height),toks={};
 [].slice.call(content.querySelectorAll('img,svg,canvas,video')).forEach(function(im){if(im.closest(CFG.excludeSelector))return;var r=im.getBoundingClientRect();if(r.width*r.height<ca*0.12)return;var cx=(r.left+r.width/2-cr.left)/cr.width;toks['visual-'+(cx<0.42?'left':cx>0.58?'right':'center')]=1;});
 [].slice.call(content.querySelectorAll('*')).forEach(function(el){var cs=getComputedStyle(el);
  var row=cs.display.indexOf('grid')>=0||(cs.display.indexOf('flex')>=0&&cs.flexDirection.indexOf('row')===0);if(!row)return;
 var all=[].slice.call(el.children).filter(function(c){return getComputedStyle(c).display!=='none';});var k=all.filter(function(c){var r=c.getBoundingClientRect();return r.height>cr.height*0.2&&r.width>60;});if(k.length<3)return;var ws=k.map(function(c){return c.getBoundingClientRect().width;});if(Math.min.apply(null,ws)/Math.max.apply(null,ws)<0.75)return;
  var boxed=k.every(function(c){var st=getComputedStyle(c);var bg=st.backgroundColor;var hasBg=bg&&bg!=='transparent'&&!/rgba\\(\\d+, \\d+, \\d+, 0\\)/.test(bg);var fullBorder=['Top','Right','Bottom','Left'].every(function(sd){return parseFloat(st['border'+sd+'Width'])>0;});return hasBg||fullBorder;});
  if(!boxed)return;toks[all.length>k.length?'flow-row':'card-row']=1;});
 if(content.querySelector('ul li,ol li'))toks['bullets']=1;
 var lt=Object.keys(toks).sort().join('+')||'text';
 out.slides.push({n:n,fingerprint:sig(content,2),layout:lt,text:text,headline:head});
 if(/\\u2014/.test(sl.innerText||''))F(n,'em-dash','error','Em dash in visible text');
 if(!foot&&content===sl)return;
 [].slice.call(content.querySelectorAll('*')).forEach(function(el){
  if(el.closest(CFG.excludeSelector))return;var cs=getComputedStyle(el);if(cs.display==='none'||cs.visibility==='hidden')return;
  var r=el.getBoundingClientRect();if(r.width<2||r.height<2)return;
  var leaf=!el.children.length||el.tagName==='IMG'||el.tagName==='svg';
  if(foot&&leaf&&r.bottom>ft-CFG.footerGap&&r.top<ft)F(n,'footer-clearance','error',label(el)+' ends '+Math.round(ft-r.bottom)+'px from the footer');
  if(content!==sl&&leaf){if(r.right>cr.right+2)F(n,'right-margin','error',label(el)+' runs '+Math.round(r.right-cr.right)+'px past the right margin');if(r.left<cr.left-2)F(n,'left-margin','error',label(el)+' starts '+Math.round(cr.left-r.left)+'px left of the margin');}
  if((cs.overflow==='hidden'||cs.overflowY==='hidden'||cs.overflow==='clip')&&el.scrollHeight>el.clientHeight+2&&el.children.length&&el.tagName!=='IMG')F(n,'overflow','error',label(el)+' clips '+(el.scrollHeight-el.clientHeight)+'px of content');
  var disp=cs.display;var row=(disp==='grid'||disp==='inline-grid')||((disp==='flex'||disp==='inline-flex')&&cs.flexDirection.indexOf('row')===0);
  if(row){var kids=[].slice.call(el.children).filter(function(k){var kr=k.getBoundingClientRect();return kr.width>40&&getComputedStyle(k).display!=='none';});
   if(kids.length>=2){var rows={};kids.forEach(function(k){var kr=k.getBoundingClientRect();var key=Math.round(kr.top/6);(rows[key]=rows[key]||[]).push(k);});
    Object.keys(rows).forEach(function(key){var g=rows[key];if(g.length<2)return;var ws=g.map(function(k){return k.getBoundingClientRect().width;});var mx=Math.max.apply(null,ws),mn=Math.min.apply(null,ws);if(mn/mx<0.7)return;
     var tops=g.map(function(k){var hd=k.querySelector('h3,h4,.v,b,strong');return hd?hd.getBoundingClientRect().top:null;});if(tops.some(function(t){return t===null;}))return;
     var spread=Math.max.apply(null,tops)-Math.min.apply(null,tops);if(spread>CFG.alignTolerance)F(n,'row-alignment','warning','Headings in '+label(el)+' row are offset by '+Math.round(spread)+'px');});}}
 });
});
document.documentElement.setAttribute('data-deck-review',btoa(unescape(encodeURIComponent(JSON.stringify(out)))));}
if(document.readyState==='complete')run();else window.addEventListener('load',run);})();</script>`;
}

/**
 * Run Chromium `--dump-dom` and return the serialized DOM. The output is read
 * as a stream and the browser is stopped as soon as the closing `</html>`
 * arrives, rather than waiting for stdout EOF: a Windows browser launched
 * from WSL leaves helper processes holding the pipe open (see runHeadless), so
 * EOF may never come. A hard timeout kills the browser and fails loudly.
 */
async function dumpDom(
  htmlPath: string,
  width: number,
  height: number,
  timeoutMs = 120_000,
): Promise<string> {
  const browser = await resolveBrowser();
  // swamp-quality-ignore deno-command: launches the headless browser that measures the deck
  const child = new Deno.Command(browser.bin, {
    args: [
      "--headless=new",
      "--disable-gpu",
      "--hide-scrollbars",
      ...chromiumSandboxFlags(),
      `--window-size=${width},${height}`,
      "--virtual-time-budget=20000",
      "--dump-dom",
      // A bare path, translated for the browser, as runHeadless passes it.
      await browser.toBrowserPath(htmlPath),
    ],
    stdout: "piped",
    stderr: "null",
  }).spawn();
  const reader = child.stdout.getReader();
  let timedOut = false;
  const timer = setTimeout(() => {
    timedOut = true;
    try {
      child.kill("SIGKILL");
    } catch { /* already exited */ }
    reader.cancel().catch(() => {});
  }, timeoutMs);
  const decoder = new TextDecoder();
  let dom = "";
  try {
    while (!/<\/html>\s*$/i.test(dom)) {
      const { value, done } = await reader.read();
      if (done) break;
      dom += decoder.decode(value, { stream: true });
    }
  } finally {
    clearTimeout(timer);
    await reader.cancel().catch(() => {});
    try {
      child.kill("SIGKILL");
    } catch { /* already exited */ }
  }
  if (timedOut) {
    throw new Error(
      `Headless browser (${browser.label}) timed out after ${timeoutMs}ms while measuring the deck and was killed.`,
    );
  }
  return dom;
}

/**
 * Render a grid of slides to one PNG: CSS zoom lays the slides out as a
 * contact sheet, a badge marks each slide number, and slides outside
 * [from, to] are hidden so the same deck can be cut into review chunks.
 */
async function renderSlideSheet(
  html: string,
  dir: string,
  outPath: string,
  opts: {
    slideSelector: string;
    cols: number;
    zoom: number;
    from: number;
    to: number;
    pageWidth: number;
    pageHeight: number;
  },
): Promise<string | undefined> {
  const count = opts.to - opts.from + 1;
  const rows = Math.ceil(count / opts.cols);
  const gap = 48;
  const w = Math.ceil(
    (opts.cols * opts.pageWidth + (opts.cols + 1) * gap) * opts.zoom,
  );
  const h = Math.ceil((rows * (opts.pageHeight + gap) + gap) * opts.zoom);
  const css =
    `<style>html,body{margin:0!important;background:#8a8f98!important;height:auto!important;overflow:visible!important}
body{zoom:${opts.zoom};display:grid!important;grid-template-columns:repeat(${opts.cols},${opts.pageWidth}px);gap:${gap}px;padding:${gap}px;width:max-content!important}
${opts.slideSelector}{margin:0!important;box-shadow:0 2px 10px rgba(0,0,0,.35);position:relative}
.__dr-badge{position:absolute;right:-1px;bottom:-1px;z-index:99999;background:#d6202f;color:#fff;font:700 30px/1 -apple-system,Helvetica,Arial,sans-serif;padding:8px 16px;border-top-left-radius:10px}</style>
<script>document.addEventListener('DOMContentLoaded',function(){[].slice.call(document.querySelectorAll(${
      JSON.stringify(opts.slideSelector)
    })).forEach(function(s,i){var n=i+1;if(n<${opts.from}||n>${opts.to}){s.style.display='none';return;}var b=document.createElement('div');b.className='__dr-badge';b.textContent=n;s.appendChild(b);});});</script>`;
  const sheetHtml = intoHead(html, css);
  const tmp = `${dir}/.deck-review-sheet-${crypto.randomUUID()}.html`;
  await Deno.writeTextFile(tmp, sheetHtml);
  try {
    await runHeadless(
      [
        "--headless=new",
        "--disable-gpu",
        "--hide-scrollbars",
        `--window-size=${w},${h}`,
        "--virtual-time-budget=15000",
      ],
      [{ flag: "screenshot", path: outPath }],
      { kind: "file", path: tmp },
    );
  } finally {
    await Deno.remove(tmp).catch(() => {});
  }
  return (await pathExists(outPath)) ? outPath : undefined;
}

/** Most repeated-phrase findings one review reports (see phrasesTruncated). */
const MAX_PHRASE_FINDINGS = 25;

const PHRASE_STOPWORDS = new Set(
  "a an and are as at be by for from in into is it its of on or our so that the their this to with we you your can every one all more what"
    .split(" "),
);

/**
 * Word n-grams (n = minWords) that appear on two or more different slides,
 * with overlapping grams on the same slide set merged into one entry.
 */
function repeatedPhrases(
  slides: PageSlide[],
  minWords: number,
): { phrase: string; slides: number[] }[] {
  const seen = new Map<string, Set<number>>();
  for (const s of slides) {
    const words = s.text.toLowerCase().replace(/[^a-z0-9'\s-]/g, " ").split(
      /\s+/,
    ).filter(Boolean);
    const mine = new Set<string>();
    for (let i = 0; i + minWords <= words.length; i++) {
      const gram = words.slice(i, i + minWords);
      if (gram.filter((w) => !PHRASE_STOPWORDS.has(w)).length < 2) continue;
      mine.add(gram.join(" "));
    }
    for (const g of mine) {
      if (!seen.has(g)) seen.set(g, new Set());
      seen.get(g)!.add(s.n);
    }
  }
  const hits = [...seen.entries()].filter(([, v]) => v.size >= 2)
    .map(([phrase, v]) => ({ phrase, slides: [...v].sort((a, b) => a - b) }));
  // Collapse overlapping grams that hit the same slide set into one entry.
  const bySet = new Map<string, { phrase: string; slides: number[] }>();
  for (const h of hits) {
    const k = h.slides.join(",");
    const prev = bySet.get(k);
    if (!prev) bySet.set(k, h);
    else if (!prev.phrase.includes(h.phrase)) prev.phrase += " / " + h.phrase;
  }
  return [...bySet.values()];
}

/** Most frequent value in `xs` (compared by JSON), or undefined when empty. */
function modeOf<T>(xs: T[]): T | undefined {
  const m = new Map<string, { v: T; c: number }>();
  for (const x of xs) {
    const k = JSON.stringify(x);
    const e = m.get(k) ?? { v: x, c: 0 };
    e.c++;
    m.set(k, e);
  }
  return [...m.values()].sort((a, b) => b.c - a.c)[0]?.v;
}

// ============================================================================
// Model definition
// ============================================================================

/** The parts of swamp's method context these methods use. */
interface MethodContext {
  globalArgs: z.infer<typeof GlobalArgsSchema>;
  repoDir: string;
  logger: {
    info: (msg: string, props?: Record<string, unknown>) => void;
  };
  writeResource: (
    spec: string,
    name: string,
    data: unknown,
  ) => Promise<unknown>;
}

/** Arguments for the `listModels` method. */
const ListModelsArgsSchema = z.object({
  filter: z.string().optional().describe(
    "Only keep model IDs containing this substring (for example gpt-6).",
  ),
  outputName: z.string().default("models"),
});

/** Arguments for the `analyze` method. */
const AnalyzeArgsSchema = z.object({
  filePath: z.string().describe(
    "Absolute path to the .pptx or .docx file",
  ),
  outputName: z.string().default("analysis"),
});

/** Arguments for the `design` method. */
const DesignArgsSchema = z.object({
  instructions: z.string().describe(
    "Design and content direction — describe the visual style, layout, colors, and what content to include. E.g., 'Modern proposal for Acme Corp, navy and white color scheme, clean layout with geometric accents, two-column sections where appropriate. Cover page with large color block and company name.'",
  ),
  contentSource: z.string().optional().describe(
    "Optional: absolute path to a .docx file to extract content from. The design method will pull the text and restructure it into the new design. If omitted, GPT generates content based on instructions alone.",
  ),
  context: z.string().optional().describe(
    "Additional context — company info, client details, scope data, brand guidelines, etc.",
  ),
  model: modelArg(DEFAULT_DESIGN_MODEL),
  outputName: z.string().default("designed"),
});

/** Arguments for the `enhance` method. */
const EnhanceArgsSchema = z.object({
  filePath: z.string().describe(
    "Absolute path to the .pptx or .docx file",
  ),
  instructions: z.string().describe("What to change in the text content"),
  model: modelArg(DEFAULT_TEXT_MODEL),
  outputName: z.string().default("enhanced"),
});

/** Arguments for the `generate` method. */
const GenerateArgsSchema = z.object({
  templatePath: z.string().describe(
    "Absolute path to the template .pptx or .docx file",
  ),
  instructions: z.string().describe("What content to generate"),
  context: z.string().optional().describe("Additional context"),
  model: modelArg(DEFAULT_TEXT_MODEL),
  outputName: z.string().default("generated"),
});

/** Arguments for the `compose` method. */
const ComposeArgsSchema = z.object({
  outline: z.string().describe(
    "Outline, brief, or source notes that compose will expand into slide content.",
  ),
  templatePath: z.string().describe(
    "Absolute path to the .pptx template. Each slide in the template becomes one card; pre-trim or duplicate slides in the template to control the final card count.",
  ),
  tone: z.string().optional().describe(
    "Voice/tone (e.g., 'executive briefing', 'technical deep dive', 'sales pitch').",
  ),
  audience: z.string().optional().describe(
    "Who's reading the deck (e.g., 'CIO and IT directors', 'AV trade press').",
  ),
  additionalInstructions: z.string().optional().describe(
    "Extra direction — what to emphasize, what to avoid, brand voice notes.",
  ),
  includeSpeakerNotes: z.boolean().default(true).describe(
    "Generate speaker notes for each slide (written into the body placeholder of the notes slide each slide links to in its .rels, when the template has one).",
  ),
  model: modelArg(DEFAULT_DESIGN_MODEL),
  outputName: z.string().default("composed-deck"),
});

/** Arguments for the `webpageDesign` method. */
const WebpageDesignArgsSchema = z.object({
  brief: z.string().describe(
    "What the page is for and the content/copy it should contain. Include headings, body copy, and any required sections.",
  ),
  references: z.array(z.string()).min(1).describe(
    "Reference design images — local file paths (.png/.jpg/.webp/.gif) or http(s) URLs. The model uses these for visual cues only; copy must come from the brief.",
  ),
  styleNotes: z.string().optional().describe(
    "Extra style direction — brand color overrides, fonts to prefer, accessibility requirements, etc.",
  ),
  fontFiles: z.array(
    z.object({
      family: z.string().describe("font-family name to expose in CSS"),
      path: z.string().describe(
        "local .woff2/.woff/.ttf/.otf file to embed",
      ),
      weight: z.number().int().default(400),
      style: z.enum(["normal", "italic"]).default("normal"),
    }),
  ).default([]).describe(
    "Local font files embedded as @font-face data URIs AFTER generation. The model is only told the families exist and is forbidden from writing @font-face/@import/base64 itself — font bytes must never round-trip through the model.",
  ),
  inlineLocalAssets: z.boolean().default(false).describe(
    "After generation, inline every local absolute-path image reference (img src and CSS url()) as a data URI so the HTML file is fully self-contained and portable.",
  ),
  deckContract: z.boolean().default(false).describe(
    "Treat the output as a paginated slide deck: append hard sizing/fragmentation rules to the prompt, inject print-safety guard CSS after generation, validate referenced local assets exist, and check the rendered PDF's page count against the slide count.",
  ),
  pageWidth: z.number().int().default(1280).describe(
    "Deck page width in px (used when deckContract is true).",
  ),
  pageHeight: z.number().int().default(720).describe(
    "Deck page height in px (used when deckContract is true).",
  ),
  responsive: z.boolean().default(true).describe(
    "Include mobile-first responsive layout with media queries.",
  ),
  renderPreview: z.boolean().default(false).describe(
    "If true, render the HTML to a PNG screenshot (and PDF) via headless Chromium.",
  ),
  model: modelArg(DEFAULT_DESIGN_MODEL),
  outputName: z.string().default("webpage"),
});

/** Arguments for the `reviewDeck` method. */
const ReviewDeckArgsSchema = z.object({
  htmlPath: z.string().describe(
    "Absolute path to the built deck HTML (one element per slide, fixed page size).",
  ),
  outputName: z.string().default("deck-review"),
  reviewDir: z.string().optional().describe(
    "Directory for the contact sheet and review images. Defaults to a `review` folder next to the deck.",
  ),
  pageWidth: z.number().int().default(1280),
  pageHeight: z.number().int().default(720),
  slideSelector: z.string().default("section.slide"),
  contentSelector: z.string().default(".content").describe(
    "Element inside each slide that defines the content margins.",
  ),
  headlineSelector: z.string().default("h2"),
  footerSelector: z.string().default(".footer"),
  excludeSelector: z.string().default(".footer,.bar,.tab,.stripe")
    .describe(
      "Chrome repeated on every slide; excluded from text and layout checks.",
    ),
  footerGap: z.number().default(8).describe(
    "Minimum px between content and the footer.",
  ),
  alignTolerance: z.number().default(4).describe(
    "Max px offset allowed between headings in the same row, and between a slide's headline and the deck's usual headline position.",
  ),
  maxLayoutUses: z.number().int().default(3).describe(
    "Warn when one layout fingerprint is used on more slides than this.",
  ),
  phraseWords: z.number().int().min(3).default(4).describe(
    "Flag word sequences of this length that appear on two or more slides.",
  ),
  critique: z.boolean().default(true).describe(
    "Send numbered slide sheets to GPT vision for a design critique.",
  ),
  model: modelArg(DEFAULT_DESIGN_MODEL),
  houseRules: z.string().default(
    "every content slide's headline sits at the same top-left position; content is left-aligned on fixed margins; the footer, page number and logo repeat on every slide.",
  ).describe(
    "Deliberate layout conventions the critique must not report as problems.",
  ),
  failOn: z.enum(["error", "warning", "never"]).default("warning")
    .describe("Lowest severity that makes the review fail."),
  waive: z.array(z.string()).default([]).describe(
    "Findings to accept: a check name (`repeated-phrase`) or `slide:check` (`7:layout-repeat`).",
  ),
});

/**
 * `@dougschaefer/openai-document` model — OpenAI-driven document and
 * webpage generation across .pptx, .docx, PDF, and HTML. Analyze
 * parses an Office file into a structured content tree; enhance
 * rewrites text in-place while preserving formatting; generate
 * populates a template with fresh GPT-authored content. Compose
 * expands a short outline into a fully-populated deck against a
 * theme template. Design produces a pixel-precise PDF from natural-
 * language design instructions, and webpageDesign emits a self-
 * contained HTML/CSS page from reference design images via GPT
 * vision. reviewDeck lints a built HTML deck for layout and
 * repetition problems, renders contact sheets, and can add a GPT vision
 * critique before export; listModels reports the models the key can
 * use and their shutdown dates. Every OpenAI-calling method accepts any
 * current model ID and checks it against GET /v1/models/{id} first.
 * Auth is an OpenAI API key supplied via globalArguments
 * (vault-resolved). The design and webpageDesign renderPreview
 * paths render via resolveBrowser(): a SWAMP_CHROMIUM_BIN override, a Windows
 * Chrome/Edge when running under WSL, or chromium-browser on PATH.
 */
export const model = {
  type: "@dougschaefer/openai-document",
  version: "2026.12.14.2",
  globalArguments: GlobalArgsSchema,
  // globalArguments are unchanged, so the upgrade is a no-op; swamp still
  // needs the chain so existing instances move to the new version cleanly.
  upgrades: [
    {
      toVersion: "2026.12.14.1",
      description:
        "Accept any model ID with a pre-call model check, move defaults off GPT-4o/4.1, add listModels and reviewDeck; globalArguments unchanged",
      upgradeAttributes: (old: Record<string, unknown>) => old,
    },
    {
      toVersion: "2026.12.14.2",
      description:
        "License metadata only. No change to globalArguments, methods or resource data.",
      upgradeAttributes: (old: Record<string, unknown>) => old,
    },
  ],
  resources: {
    analysis: {
      description: "Parsed document structure and content",
      schema: z.object({
        filePath: z.string(),
        fileType: z.enum(["pptx", "docx"]),
        slideCount: z.number().optional(),
        sectionCount: z.number().optional(),
        paragraphCount: z.number().optional(),
        content: z.string().describe("JSON stringified content structure"),
      }),
      lifetime: "infinite" as const,
      garbageCollection: 10,
    },
    document: {
      description: "Designed, generated, or enhanced document file",
      schema: z.object({
        sourceFile: z.string().optional(),
        outputFile: z.string(),
        fileType: z.enum(["pptx", "docx", "pdf", "html"]),
        instructions: z.string(),
        model: z.string(),
        replacementsRequested: z.number().int().optional().describe(
          "enhance/generate/compose: text replacements the model proposed",
        ),
        replacementsApplied: z.number().int().optional().describe(
          "enhance/generate/compose: proposed replacements that matched document text (the method fails when this is 0 and replacementsRequested is not)",
        ),
        embeddedFonts: z.array(z.string()).optional().describe(
          "webpageDesign: font families embedded from fontFiles",
        ),
        inlinedAssets: z.number().int().optional().describe(
          "webpageDesign: local assets inlined as data URIs",
        ),
        preflight: z.object({
          slideCount: z.number().int(),
          pdfPages: z.number().int().nullable(),
          pageCountMatch: z.boolean().nullable(),
          missingAssets: z.array(z.string()),
        }).optional().describe(
          "webpageDesign with deckContract: slide count vs rendered PDF pages (pageCountMatch is null when no PDF was rendered) and missing local assets",
        ),
      }),
      lifetime: "infinite" as const,
      garbageCollection: 5,
    },
    deckReview: {
      description:
        "Design-polish review of a built HTML deck: layout and repetition findings, contact sheet, critique and a pass/fail verdict",
      schema: z.object({
        deckPath: z.string(),
        slideCount: z.number(),
        passed: z.boolean(),
        failOn: z.string(),
        counts: z.object({
          error: z.number(),
          warning: z.number(),
          info: z.number(),
          waived: z.number(),
          blocking: z.number(),
        }),
        findings: z.array(z.object({
          slide: z.number(),
          check: z.string(),
          severity: z.enum(["error", "warning", "info"]),
          detail: z.string(),
          waived: z.boolean(),
        })),
        repeatedLayouts: z.array(
          z.object({ fingerprint: z.string(), slides: z.array(z.number()) }),
        ),
        repeatedPhrases: z.array(
          z.object({ phrase: z.string(), slides: z.array(z.number()) }),
        ),
        phrasesTruncated: z.boolean().describe(
          `True when more than ${MAX_PHRASE_FINDINGS} repeated phrases were found and only the first ${MAX_PHRASE_FINDINGS} are reported.`,
        ),
        contactSheet: z.string().nullable(),
        reviewSheets: z.array(z.string()),
        summaryPath: z.string(),
        critiqueModel: z.string().nullable(),
        reviewedAt: z.string(),
      }),
      lifetime: "infinite" as const,
      garbageCollection: 20,
    },
    models: {
      description:
        "OpenAI models visible to the API key, with any announced shutdown date",
      schema: z.object({
        count: z.number(),
        shuttingDown: z.number().describe(
          "How many listed models have an announced shutdown_date.",
        ),
        models: z.array(z.object({
          id: z.string(),
          created: z.number().nullable(),
          ownedBy: z.string().nullable(),
          shutdownDate: z.string().nullable(),
        })),
        fetchedAt: z.string(),
      }),
      lifetime: "infinite" as const,
      garbageCollection: 10,
    },
  },
  methods: {
    // ================================================================
    // listModels
    // ================================================================
    listModels: {
      description:
        "List the OpenAI models this API key can use (GET /v1/models), with each model's announced shutdown_date, so a model ID can be checked before it is passed to another method. Read-only; spends no tokens.",
      arguments: ListModelsArgsSchema,
      execute: async (
        args: z.infer<typeof ListModelsArgsSchema>,
        context: MethodContext,
      ) => {
        context.logger.info("Listing OpenAI models{filter}", {
          filter: args.filter ? ` matching ${args.filter}` : "",
        });
        const res = await fetch("https://api.openai.com/v1/models", {
          headers: { Authorization: `Bearer ${context.globalArgs.apiKey}` },
        });
        if (!res.ok) {
          throw new Error(
            `OpenAI list models failed (${res.status}): ${await res.text()}`,
          );
        }
        const json = await res.json() as { data?: OpenAIModelInfo[] };
        const models = (json.data ?? [])
          .filter((m) => !args.filter || m.id.includes(args.filter))
          .map((m) => ({
            id: m.id,
            created: m.created ?? null,
            ownedBy: m.owned_by ?? null,
            shutdownDate: m.shutdown_date ?? null,
          }))
          .sort((a, b) => a.id.localeCompare(b.id));
        const shuttingDown = models.filter((m) => m.shutdownDate).length;
        context.logger.info(
          "{count} OpenAI model(s) listed, {shutting} with an announced shutdown date",
          { count: models.length, shutting: shuttingDown },
        );
        const handle = await context.writeResource("models", args.outputName, {
          count: models.length,
          shuttingDown,
          models,
          fetchedAt: new Date().toISOString(),
        });
        return { dataHandles: [handle] };
      },
    },
    // ================================================================
    // analyze
    // ================================================================
    analyze: {
      description:
        "Parse a .pptx or .docx file and return its structure, sections, and text content.",
      arguments: AnalyzeArgsSchema,
      execute: async (
        args: z.infer<typeof AnalyzeArgsSchema>,
        context: MethodContext,
      ) => {
        const lower = args.filePath.toLowerCase();
        const fileType = lower.endsWith(".pptx")
          ? "pptx"
          : lower.endsWith(".docx")
          ? "docx"
          : null;
        if (!fileType) {
          throw new Error("Unsupported file type. Must be .pptx or .docx");
        }

        context.logger.info("Analyzing {type}: {path}", {
          type: fileType,
          path: args.filePath,
        });
        const zip = await OoxmlZip.load(await Deno.readFile(args.filePath));

        let content: unknown;
        let slideCount: number | undefined;
        let sectionCount: number | undefined;
        let paragraphCount: number | undefined;

        if (fileType === "pptx") {
          const { slides, metadata } = await parsePptx(zip);
          slideCount = slides.length;
          content = { fileType, slides, metadata };
        } else {
          const docXml = await zip.file("word/document.xml")?.async("string");
          if (!docXml) throw new Error("Invalid .docx");
          const { sections, allText } = analyzeDocxStructure(docXml);
          sectionCount = sections.length;
          paragraphCount = allText.length;
          content = {
            fileType,
            sections,
            metadata: { sectionCount, paragraphCount },
          };
        }

        const handle = await context.writeResource(
          "analysis",
          args.outputName,
          {
            filePath: args.filePath,
            fileType,
            slideCount,
            sectionCount,
            paragraphCount,
            content: JSON.stringify(content, null, 2),
          },
        );
        return { dataHandles: [handle] };
      },
    },

    // ================================================================
    // design — HTML/CSS → PDF via GPT + headless Chromium
    // ================================================================
    design: {
      description:
        "Design a professional document as PDF. GPT generates complete HTML with inline CSS based on your design instructions and content, then headless Chromium renders it to a pixel-perfect PDF. Supports designing from scratch, from a content description, or from an existing .docx file's extracted content.",
      arguments: DesignArgsSchema,
      execute: async (
        args: z.infer<typeof DesignArgsSchema>,
        context: MethodContext,
      ) => {
        const g = context.globalArgs;
        await ensureModel(g.apiKey, args.model, context.logger);

        // Extract content from source document if provided
        let sourceContent = "";
        if (args.contentSource) {
          context.logger.info("Extracting content from: {path}", {
            path: args.contentSource,
          });
          const zip = await OoxmlZip.load(
            await Deno.readFile(args.contentSource),
          );
          const docXml = await zip.file("word/document.xml")?.async("string");
          if (!docXml) throw new Error("Invalid .docx source file");
          const { sections } = analyzeDocxStructure(docXml);
          sourceContent = sections
            .map((s) => {
              const body = s.paragraphs.join("\n\n");
              return s.headingStyle !== "none"
                ? `## ${s.heading}\n\n${body}`
                : body;
            })
            .join("\n\n");
          context.logger.info("Extracted {chars} characters of content", {
            chars: sourceContent.length,
          });
        }

        const systemPrompt =
          `You are an expert document designer who creates stunning, professional business documents using HTML and CSS. You produce complete, self-contained HTML files that render beautifully when printed to PDF.

OUTPUT: Return ONLY a complete HTML document. No explanation, no markdown fences, no commentary — just the HTML starting with <!DOCTYPE html> and ending with </html>.

DESIGN REQUIREMENTS:
- The document must be print-optimized for US Letter (8.5" × 11") pages
- Use @page CSS rules to set margins and page size
- Use page-break-before/page-break-after to control page breaks between major sections
- All CSS must be inline in a <style> tag — no external resources except Google Fonts
- You may use Google Fonts via @import for modern typography (e.g., Inter, Poppins, Montserrat, Open Sans)
- Use CSS for ALL visual design: backgrounds, geometric shapes (via pseudo-elements, borders, gradients), column layouts (CSS grid/flexbox), whitespace, color blocks
- No JavaScript

DESIGN QUALITY — this is critical:
- Study professional document templates from design agencies. The output should look like it was designed in InDesign, not generated by a computer.
- Use large geometric color blocks to define visual zones on each page (like a colored left third, or a top banner spanning the page)
- Create visual hierarchy through size, weight, color, and spacing — not just bold/italic
- Generous whitespace. Don't pack content. Let the design breathe.
- Section headings should be design elements themselves, not just bigger text — use background colors, overlapping shapes, accent lines
- Use two-column layouts where appropriate for body content
- Cover page should be visually striking — large color block, company name prominent, minimal text
- Tables should be clean and modern — no heavy borders, use alternating row shading and header styling
- Footer with page numbers on each page
- Consistent color theme throughout — primary color for major elements, accent for highlights, neutrals for backgrounds

PAGE STRUCTURE for a typical business proposal:
1. Cover page (visually bold, large color block, project title, company names)
2. Letter/introduction page
3. Content sections (scope, phases, deliverables, etc.)
4. Pricing/table pages
5. Signature/closing page

CSS TECHNIQUES to use:
- background-color on divs for color blocks
- CSS Grid for multi-column layouts
- position: relative/absolute for overlapping geometric elements
- border-left: 4px solid <color> for accent bars
- clip-path or border-radius for geometric shapes
- linear-gradient for subtle backgrounds
- box-shadow for depth on cards/callouts
- ::before/::after pseudo-elements for decorative shapes`;

        let userMsg = `DESIGN INSTRUCTIONS: ${args.instructions}`;

        if (args.context) {
          userMsg += `\n\nADDITIONAL CONTEXT:\n${args.context}`;
        }

        if (sourceContent) {
          userMsg +=
            `\n\nDOCUMENT CONTENT TO INCORPORATE (restructure and design this content — preserve all factual details, pricing, and scope items but improve the presentation):\n\n${sourceContent}`;
        }

        context.logger.info("Generating HTML design with {model}", {
          model: args.model,
        });
        const htmlContent = await chatCompletion(
          g.apiKey,
          args.model,
          systemPrompt,
          userMsg,
          16000,
        );

        // Strip any markdown fences if GPT wraps it
        const cleanHtml = htmlContent
          .replace(/^```html\n?/i, "")
          .replace(/\n?```$/i, "")
          .trim();

        // Write HTML file
        const outputDir = `${context.repoDir}/.swamp/generated-documents`;
        await Deno.mkdir(outputDir, { recursive: true });
        const timestamp = Date.now();
        const htmlPath = `${outputDir}/${args.outputName}-${timestamp}.html`;
        const pdfPath = `${outputDir}/${args.outputName}-${timestamp}.pdf`;

        await Deno.writeTextFile(htmlPath, cleanHtml);
        context.logger.info("HTML saved to {path} ({size} chars)", {
          path: htmlPath,
          size: cleanHtml.length,
        });

        // Render to PDF via the resolved headless browser (Chromium/Chrome/Edge)
        context.logger.info("Rendering PDF via {browser}", {
          browser: (await resolveBrowser()).label,
        });
        const chromiumResult = await runHeadless(
          [
            "--headless",
            "--disable-gpu",
            "--disable-software-rasterizer",
            "--print-to-pdf-no-header",
            "--no-pdf-header-footer",
          ],
          [{ flag: "print-to-pdf", path: pdfPath }],
          { kind: "file", path: htmlPath },
        );

        if (!chromiumResult.success) {
          // A headless browser often returns non-zero in WSL (DBus noise) yet
          // still writes the PDF, so treat the output file as the source of
          // truth rather than the exit code.
          try {
            await Deno.stat(pdfPath);
            context.logger.info(
              "Browser returned non-zero but the PDF was created (treating as success)",
            );
          } catch {
            throw new Error(
              "PDF rendering failed: the headless browser produced no output file.",
            );
          }
        }

        const pdfStat = await Deno.stat(pdfPath);
        context.logger.info("PDF rendered: {path} ({size} bytes)", {
          path: pdfPath,
          size: pdfStat.size,
        });

        await maybeCopyToOutputDir(
          pdfPath,
          `${args.outputName}-${timestamp}.pdf`,
        );

        const handle = await context.writeResource(
          "document",
          args.outputName,
          {
            sourceFile: args.contentSource,
            outputFile: pdfPath,
            fileType: "pdf",
            instructions: args.instructions,
            model: args.model,
          },
        );

        return { dataHandles: [handle] };
      },
    },

    // ================================================================
    // enhance — text content modification on .docx/.pptx
    // ================================================================
    enhance: {
      description:
        "Enhance or modify text content of a .pptx or .docx using GPT, preserving formatting and design.",
      arguments: EnhanceArgsSchema,
      execute: async (
        args: z.infer<typeof EnhanceArgsSchema>,
        context: MethodContext,
      ) => {
        const fileType = ooxmlFileType("enhance", args.filePath);
        const g = context.globalArgs;
        await ensureModel(g.apiKey, args.model, context.logger);
        context.logger.info("Enhancing {type} with {model}", {
          type: fileType,
          model: args.model,
        });
        const zip = await OoxmlZip.load(await Deno.readFile(args.filePath));
        let requested = 0;
        let applied = 0;

        if (fileType === "pptx") {
          const { slides } = await parsePptx(zip);
          const content = slides.map((s) =>
            `Slide ${s.index}: Title: "${s.title}"\nContent: ${
              s.textBlocks.join(" | ")
            }`
          ).join("\n\n");
          const resp = await chatCompletion(
            g.apiKey,
            args.model,
            `You are a document editor. Return ONLY a JSON array: [{"slide": <num>, "original": "<text>", "replacement": "<text>"}]. No markdown fences.`,
            `CONTENT:\n${content}\n\nINSTRUCTIONS: ${args.instructions}`,
          );
          const reps = parseModelJson(
            "enhance",
            resp,
            z.array(SlideReplacementSchema),
          );
          requested = reps.length;
          for (const rep of reps) {
            const slide = slides.find((s) => s.index === rep.slide);
            if (!slide) continue;
            const xml = await zip.file(slide.xmlPath)?.async("string");
            if (!xml) continue;
            const r = replaceTextInXml(
              xml,
              "a:t",
              new Map([[rep.original, rep.replacement]]),
            );
            applied += r.applied;
            zip.file(slide.xmlPath, r.xml);
          }
        } else {
          const docXml = await zip.file("word/document.xml")?.async("string");
          if (!docXml) throw new Error("Invalid .docx");
          const { allText } = analyzeDocxStructure(docXml);
          const content = allText.map((t) => `[${t.index}] ${t.text}`).join(
            "\n",
          );
          const resp = await chatCompletion(
            g.apiKey,
            args.model,
            `You are a document editor. Return ONLY a JSON array: [{"original": "<text>", "replacement": "<text>"}]. No markdown fences.`,
            `CONTENT:\n${content}\n\nINSTRUCTIONS: ${args.instructions}`,
          );
          const reps = new Map(
            parseModelJson("enhance", resp, z.array(DocxReplacementSchema))
              .map((r) => [r.original, r.replacement]),
          );
          requested = reps.size;
          const r = replaceTextInXml(docXml, "w:t", reps);
          applied = r.applied;
          zip.file("word/document.xml", r.xml);
        }
        checkReplacements("enhance", requested, applied, context.logger);

        const outputDir = `${context.repoDir}/.swamp/generated-documents`;
        await Deno.mkdir(outputDir, { recursive: true });
        const ext = fileType === "pptx" ? ".pptx" : ".docx";
        const fileName = `${args.outputName}-${Date.now()}${ext}`;
        const outputPath = `${outputDir}/${fileName}`;
        await Deno.writeFile(
          outputPath,
          await zip.generateAsync({ type: "uint8array" }),
        );
        context.logger.info("Enhanced document saved to {path}", {
          path: outputPath,
        });
        const handle = await context.writeResource(
          "document",
          args.outputName,
          {
            sourceFile: args.filePath,
            outputFile: outputPath,
            fileType,
            instructions: args.instructions,
            model: args.model,
            replacementsRequested: requested,
            replacementsApplied: applied,
          },
        );
        return { dataHandles: [handle] };
      },
    },

    // ================================================================
    // generate — populate template with GPT content
    // ================================================================
    generate: {
      description:
        "Generate a new document from a .docx/.pptx template by populating placeholders with GPT-generated content.",
      arguments: GenerateArgsSchema,
      execute: async (
        args: z.infer<typeof GenerateArgsSchema>,
        context: MethodContext,
      ) => {
        const fileType = ooxmlFileType("generate", args.templatePath);
        const g = context.globalArgs;
        await ensureModel(g.apiKey, args.model, context.logger);
        context.logger.info("Generating {type} from template", {
          type: fileType,
        });
        const zip = await OoxmlZip.load(
          await Deno.readFile(args.templatePath),
        );
        let requested = 0;
        let applied = 0;

        if (fileType === "pptx") {
          const { slides } = await parsePptx(zip);
          const structure = slides.map((s) =>
            `Slide ${s.index}: Title: "${s.title}", Content: [${
              s.textBlocks.map((t) => `"${t}"`).join(", ")
            }]`
          ).join("\n");
          const resp = await chatCompletion(
            g.apiKey,
            args.model,
            `You are a content generator. Return ONLY a JSON array: [{"slide": <num>, "original": "<placeholder>", "replacement": "<content>"}]. No markdown fences.`,
            `TEMPLATE:\n${structure}\n\nINSTRUCTIONS: ${args.instructions}${
              args.context ? `\n\nCONTEXT:\n${args.context}` : ""
            }`,
          );
          const reps = parseModelJson(
            "generate",
            resp,
            z.array(SlideReplacementSchema),
          );
          requested = reps.length;
          for (const rep of reps) {
            const slide = slides.find((s) => s.index === rep.slide);
            if (!slide) continue;
            const xml = await zip.file(slide.xmlPath)?.async("string");
            if (!xml) continue;
            const r = replaceTextInXml(
              xml,
              "a:t",
              new Map([[rep.original, rep.replacement]]),
            );
            applied += r.applied;
            zip.file(slide.xmlPath, r.xml);
          }
        } else {
          const docXml = await zip.file("word/document.xml")?.async("string");
          if (!docXml) throw new Error("Invalid .docx");
          const { allText } = analyzeDocxStructure(docXml);
          const structure = allText.map((t) => `[${t.index}] "${t.text}"`).join(
            "\n",
          );
          const resp = await chatCompletion(
            g.apiKey,
            args.model,
            `You are a content generator. Return ONLY a JSON array: [{"original": "<placeholder>", "replacement": "<content>"}]. No markdown fences.`,
            `TEMPLATE:\n${structure}\n\nINSTRUCTIONS: ${args.instructions}${
              args.context ? `\n\nCONTEXT:\n${args.context}` : ""
            }`,
          );
          const reps = new Map(
            parseModelJson("generate", resp, z.array(DocxReplacementSchema))
              .map((r) => [r.original, r.replacement]),
          );
          requested = reps.size;
          const r = replaceTextInXml(docXml, "w:t", reps);
          applied = r.applied;
          zip.file("word/document.xml", r.xml);
        }
        checkReplacements("generate", requested, applied, context.logger);

        const outputDir = `${context.repoDir}/.swamp/generated-documents`;
        await Deno.mkdir(outputDir, { recursive: true });
        const ext = fileType === "pptx" ? ".pptx" : ".docx";
        const fileName = `${args.outputName}-${Date.now()}${ext}`;
        const outputPath = `${outputDir}/${fileName}`;
        await Deno.writeFile(
          outputPath,
          await zip.generateAsync({ type: "uint8array" }),
        );
        context.logger.info("Generated document saved to {path}", {
          path: outputPath,
        });
        const handle = await context.writeResource(
          "document",
          args.outputName,
          {
            sourceFile: args.templatePath,
            outputFile: outputPath,
            fileType,
            instructions: args.instructions,
            model: args.model,
            replacementsRequested: requested,
            replacementsApplied: applied,
          },
        );
        return { dataHandles: [handle] };
      },
    },

    // ================================================================
    // compose — outline → multi-card .pptx using a theme template
    // ================================================================
    compose: {
      description:
        "Expand a text outline into a fully-populated .pptx using your supplied template as the visual theme. The template's existing slides act as layout placeholders — compose generates per-slide title, body bullets, and speaker notes via OpenAI structured output, then replaces the template's text in place. No third-party deck generator required.",
      arguments: ComposeArgsSchema,
      execute: async (
        args: z.infer<typeof ComposeArgsSchema>,
        context: MethodContext,
      ) => {
        const g = context.globalArgs;
        await ensureModel(g.apiKey, args.model, context.logger);

        const zip = await OoxmlZip.load(
          await Deno.readFile(args.templatePath),
        );
        const { slides } = await parsePptx(zip);
        if (slides.length === 0) {
          throw new Error("Template .pptx contains no slides");
        }
        context.logger.info(
          "Composing into {count} template slides with {model}",
          { count: slides.length, model: args.model },
        );

        const slideStructure = slides.map((s) => ({
          slide: s.index,
          existingTitle: s.title,
          existingBlocks: s.textBlocks,
        }));

        const systemPrompt =
          `You are a senior presentation designer. You expand an outline into structured slide content for a deck whose visual theme is locked by a supplied template.

INPUT: An outline plus a description of each template slide's existing text (title and body text blocks). The number of slides is fixed — distribute the outline across them.

OUTPUT: Return ONLY a JSON array. No prose, no fences. Schema:
[
  {
    "slide": <slide number, 1-indexed>,
    "replacements": [
      { "original": "<existing template text, exactly>", "replacement": "<new content>" }
    ],
    "speakerNotes": "<optional notes paragraph>"
  }
]

RULES:
- The "original" string MUST exactly match a string from existingTitle or existingBlocks for that slide. Do not invent placeholders.
- Replace the title with a punchy slide title. Replace body blocks with concise points or sentences that fit the layout the original block occupied (a short header block stays short, a bullet block gets bullet-style content separated by line breaks, a paragraph block gets a paragraph).
- Keep replacement length comparable to the original where layout matters; do not pack a 200-word essay into a one-line block.
- Slide 1 should be a strong title slide. Final slide should be a clean wrap (next steps, summary, or call to action).
- Speaker notes are optional but encouraged when speakerNotes generation is requested. Keep them to 2–4 sentences.
- Do not output markdown formatting in replacements (no **, no #, no ---).`;

        let userMsg =
          `OUTLINE / SOURCE MATERIAL:\n${args.outline}\n\nTEMPLATE SLIDE STRUCTURE (JSON):\n${
            JSON.stringify(slideStructure, null, 2)
          }`;
        if (args.tone) userMsg += `\n\nTONE: ${args.tone}`;
        if (args.audience) userMsg += `\n\nAUDIENCE: ${args.audience}`;
        if (args.additionalInstructions) {
          userMsg +=
            `\n\nADDITIONAL INSTRUCTIONS: ${args.additionalInstructions}`;
        }
        if (!args.includeSpeakerNotes) {
          userMsg += `\n\nSpeaker notes: omit (return empty string).`;
        }

        const resp = await chatCompletion(
          g.apiKey,
          args.model,
          systemPrompt,
          userMsg,
          12000,
        );

        const plan = parseModelJson(
          "compose",
          resp,
          z.array(ComposeSlidePlanSchema),
        );

        let requested = 0;
        let applied = 0;
        for (const slidePlan of plan) {
          const slide = slides.find((s) => s.index === slidePlan.slide);
          if (!slide) continue;
          const xml = await zip.file(slide.xmlPath)?.async("string");
          if (!xml) continue;

          const reps = new Map<string, string>();
          for (const r of slidePlan.replacements) {
            if (r.original && r.replacement) {
              reps.set(r.original, r.replacement);
            }
          }
          if (reps.size > 0) {
            requested += reps.size;
            const r = replaceTextInXml(xml, "a:t", reps);
            applied += r.applied;
            zip.file(slide.xmlPath, r.xml);
          }

          if (
            args.includeSpeakerNotes && slidePlan.speakerNotes &&
            slide.notesPath
          ) {
            const notesXml = await zip.file(slide.notesPath)?.async("string");
            if (notesXml) {
              requested += 1;
              const updated = replaceNotesBody(
                notesXml,
                slidePlan.speakerNotes,
              );
              if (updated !== undefined) {
                applied += 1;
                zip.file(slide.notesPath, updated);
              }
            }
          }
        }
        checkReplacements("compose", requested, applied, context.logger);

        const outputDir = `${context.repoDir}/.swamp/generated-documents`;
        await Deno.mkdir(outputDir, { recursive: true });
        const fileName = `${args.outputName}-${Date.now()}.pptx`;
        const outputPath = `${outputDir}/${fileName}`;
        await Deno.writeFile(
          outputPath,
          await zip.generateAsync({ type: "uint8array" }),
        );
        context.logger.info("Composed deck saved to {path}", {
          path: outputPath,
        });

        await maybeCopyToOutputDir(outputPath, fileName);

        const handle = await context.writeResource(
          "document",
          args.outputName,
          {
            sourceFile: args.templatePath,
            outputFile: outputPath,
            fileType: "pptx",
            instructions: args.outline.slice(0, 500),
            model: args.model,
            replacementsRequested: requested,
            replacementsApplied: applied,
          },
        );
        return { dataHandles: [handle] };
      },
    },

    // ================================================================
    // webpageDesign — reference designs → self-contained HTML/CSS page
    // ================================================================
    webpageDesign: {
      description:
        "Generate a self-contained responsive HTML/CSS webpage that mimics the visual language of one or more reference designs (image files or URLs). GPT vision analyzes layout, typography, color, and motifs from the references, then produces a single HTML file populated with your supplied content. Optionally renders a PNG/PDF preview via headless Chromium.",
      arguments: WebpageDesignArgsSchema,
      execute: async (
        args: z.infer<typeof WebpageDesignArgsSchema>,
        context: MethodContext,
      ) => {
        const g = context.globalArgs;
        await ensureModel(g.apiKey, args.model, context.logger);

        context.logger.info(
          "Designing webpage from {count} reference(s) with {model}",
          { count: args.references.length, model: args.model },
        );

        const systemPrompt =
          `You are an expert web designer. Given one or more reference design images, you analyze their visual language and produce a single self-contained HTML page that captures the same look and feel using new content the user provides.

OUTPUT: Return ONLY a complete HTML document starting with <!DOCTYPE html> and ending with </html>. No markdown fences, no explanation.

ANALYSIS: First study the references for:
- Overall layout and section rhythm (hero, feature grid, columns, full-bleed sections)
- Typography pairing (display vs body), weights, sizes, line-height
- Color palette — pull primary, accent, neutral, and any contrast/CTA colors
- Spacing and density (generous whitespace vs packed)
- Visual motifs (cards, gradients, geometric accents, image treatments)
- Component styles (buttons, navigation, footer)

DESIGN REQUIREMENTS:
- Single self-contained HTML file. All CSS inline in <style>. No external resources — Google Fonts via @import is allowed ONLY if the brief supplies no fonts of its own.
- Modern, accessible markup (semantic elements, alt text on images, labeled controls).
- No JavaScript unless the brief requires it; prefer CSS-only interactions.
- Use the user's content verbatim — do not invent product names, prices, or claims that aren't in the brief.
- For images, use simple <div> placeholders with CSS background-color or gradient unless the brief provides image URLs.
- If responsive is requested, design mobile-first with at least one breakpoint.
- Output should look hand-designed, not template-generated. Pull every visual cue you can from the references — color, type, spacing, decorative elements.`;

        let userText = `BRIEF / CONTENT:\n${args.brief}`;
        if (args.styleNotes) userText += `\n\nSTYLE NOTES: ${args.styleNotes}`;
        if (args.fontFiles.length > 0) {
          const families = [
            ...new Set(args.fontFiles.map((f) => `'${f.family}'`)),
          ].join(", ");
          userText +=
            `\n\nFONTS: the families ${families} are embedded into the page after generation — use them freely in font-family stacks. Do NOT write @font-face, @import, or any base64 font data yourself.`;
        }
        if (args.deckContract) {
          userText += `\n\n${
            deckContractText(args.pageWidth, args.pageHeight)
          }`;
        }
        userText += `\n\nRESPONSIVE: ${args.responsive ? "yes" : "no"}`;
        userText +=
          `\n\nThe attached images are visual references. Mimic their style; use the brief for content.`;

        const html = await chatCompletionVision(
          g.apiKey,
          args.model,
          systemPrompt,
          userText,
          args.references,
          16000,
        );
        let cleanHtml = stripHtmlFences(html);

        // Post-generation pipeline: everything deterministic happens here, in
        // order — fonts, asset validation/inlining, then print guards last so
        // nothing the model wrote can override them.
        if (args.fontFiles.length > 0) {
          cleanHtml = await injectFontFaces(cleanHtml, args.fontFiles);
          context.logger.info("Embedded {count} font face(s) as data URIs", {
            count: args.fontFiles.length,
          });
        }
        const localRefs = scanLocalAssetRefs(cleanHtml);
        const missingAssets: string[] = [];
        const foundRefs: string[] = [];
        for (const ref of localRefs) {
          try {
            const stat = await Deno.stat(ref);
            if (stat.isFile) foundRefs.push(ref);
            else missingAssets.push(ref);
          } catch {
            missingAssets.push(ref);
          }
        }
        if (missingAssets.length > 0) {
          context.logger.info(
            "WARNING: HTML references {count} local asset(s) that do not exist: {refs}",
            { count: missingAssets.length, refs: missingAssets.join(", ") },
          );
        }
        let inlinedAssets = 0;
        if (args.inlineLocalAssets && foundRefs.length > 0) {
          const r = await inlineLocalAssetRefs(cleanHtml, foundRefs);
          cleanHtml = r.html;
          inlinedAssets = r.inlined;
          context.logger.info("Inlined {count} local asset(s) as data URIs", {
            count: inlinedAssets,
          });
        }
        if (args.deckContract) {
          cleanHtml = injectDeckGuards(
            cleanHtml,
            args.pageWidth,
            args.pageHeight,
          );
        }

        const outputDir = `${context.repoDir}/.swamp/generated-documents`;
        await Deno.mkdir(outputDir, { recursive: true });
        const timestamp = Date.now();
        const htmlPath = `${outputDir}/${args.outputName}-${timestamp}.html`;
        await Deno.writeTextFile(htmlPath, cleanHtml);
        context.logger.info("HTML saved to {path} ({size} chars)", {
          path: htmlPath,
          size: cleanHtml.length,
        });

        let pdfPath: string | undefined;
        let pngPath: string | undefined;
        if (args.renderPreview) {
          pdfPath = `${outputDir}/${args.outputName}-${timestamp}.pdf`;
          pngPath = `${outputDir}/${args.outputName}-${timestamp}.png`;

          await runHeadless(
            [
              "--headless",
              "--disable-gpu",
              "--disable-software-rasterizer",
              "--print-to-pdf-no-header",
              "--no-pdf-header-footer",
            ],
            [{ flag: "print-to-pdf", path: pdfPath }],
            { kind: "file", path: htmlPath },
          );

          await runHeadless(
            [
              "--headless",
              "--disable-gpu",
              "--disable-software-rasterizer",
              "--window-size=1440,2400",
            ],
            [{ flag: "screenshot", path: pngPath }],
            { kind: "file", path: htmlPath },
          );

          try {
            await Deno.stat(pdfPath);
            context.logger.info("PDF preview rendered: {path}", {
              path: pdfPath,
            });
          } catch {
            pdfPath = undefined;
          }
          try {
            await Deno.stat(pngPath);
            context.logger.info("PNG preview rendered: {path}", {
              path: pngPath,
            });
          } catch {
            pngPath = undefined;
          }
        }

        // Deck preflight: a page count that disagrees with the slide count
        // means print fragmentation ate content — the exact failure the deck
        // guards exist to prevent — so surface it loudly instead of shipping
        // a PDF with missing slides.
        let preflight:
          | {
            slideCount: number;
            pdfPages: number | null;
            pageCountMatch: boolean | null;
            missingAssets: string[];
          }
          | undefined;
        if (args.deckContract) {
          const slideCount =
            (cleanHtml.match(/<section class="slide/g) ?? []).length;
          let pdfPages: number | undefined;
          if (pdfPath) {
            try {
              pdfPages = pdfPageCount(await Deno.readFile(pdfPath));
            } catch { /* unreadable PDF — leave undefined */ }
          }
          preflight = {
            slideCount,
            pdfPages: pdfPages ?? null,
            pageCountMatch: pdfPages === undefined
              ? null
              : pdfPages === slideCount,
            missingAssets,
          };
          if (pdfPages !== undefined && pdfPages !== slideCount) {
            context.logger.info(
              "WARNING: Deck preflight FAILED: {slides} slides but {pages} PDF pages — content is fragmenting across page boundaries",
              { slides: slideCount, pages: pdfPages },
            );
          } else {
            context.logger.info(
              "Deck preflight: {slides} slides, {pages} PDF pages, {missing} missing asset(s)",
              {
                slides: slideCount,
                pages: pdfPages ?? "unrendered",
                missing: missingAssets.length,
              },
            );
          }
        }

        await maybeCopyToOutputDir(
          htmlPath,
          `${args.outputName}-${timestamp}.html`,
        );
        if (pngPath) {
          await maybeCopyToOutputDir(
            pngPath,
            `${args.outputName}-${timestamp}.png`,
          );
        }

        const handle = await context.writeResource(
          "document",
          args.outputName,
          {
            sourceFile: args.references.join(","),
            outputFile: htmlPath,
            fileType: "html",
            instructions: args.brief.slice(0, 500),
            model: args.model,
            ...(args.fontFiles.length > 0 &&
              { embeddedFonts: args.fontFiles.map((f) => f.family) }),
            ...(inlinedAssets > 0 && { inlinedAssets }),
            ...(preflight && { preflight }),
          },
        );
        return { dataHandles: [handle] };
      },
    },
    // ================================================================
    // reviewDeck — design-polish gate for hand-built HTML decks
    // ================================================================
    reviewDeck: {
      description:
        "Review a built HTML slide deck before export: deterministic layout checks (headline position and wrapping, footer clearance, margin overflow, clipped content, row alignment, em dashes), repetition checks (the same layout on adjacent slides or overused, the same phrase on several slides), a numbered contact sheet of every slide, and an optional GPT vision design critique of balance, spacing and alignment. Writes a deckReview resource whose `passed` flag gates export.",
      arguments: ReviewDeckArgsSchema,
      execute: async (
        args: z.infer<typeof ReviewDeckArgsSchema>,
        context: MethodContext,
      ) => {
        context.logger.info("Reviewing deck {path}", { path: args.htmlPath });
        const html = await Deno.readTextFile(args.htmlPath);
        const deckDir = args.htmlPath.replace(/\/[^/]*$/, "") || ".";
        const reviewDir = args.reviewDir ?? `${deckDir}/review`;
        await Deno.mkdir(reviewDir, { recursive: true });

        const cfg: DeckReviewConfig = {
          slideSelector: args.slideSelector,
          contentSelector: args.contentSelector,
          headlineSelector: args.headlineSelector,
          footerSelector: args.footerSelector,
          excludeSelector: args.excludeSelector,
          footerGap: args.footerGap,
          alignTolerance: args.alignTolerance,
        };
        // The instrumented copy sits beside the deck so relative asset paths resolve.
        const probe = `${deckDir}/.deck-review-${crypto.randomUUID()}.html`;
        const instrumented = html.includes("</body>")
          ? html.replace(
            /<\/body>(?![\s\S]*<\/body>)/,
            deckMeasureScript(cfg) + "</body>",
          )
          : html + deckMeasureScript(cfg);
        await Deno.writeTextFile(probe, instrumented);
        let dom: string;
        try {
          dom = await dumpDom(probe, args.pageWidth, args.pageHeight);
        } finally {
          await Deno.remove(probe).catch(() => {});
        }
        const m = dom.match(/data-deck-review="([^"]+)"/);
        if (!m) {
          throw new Error(
            "Deck review produced no measurements: the headless browser did not finish loading the deck. Check that the HTML opens in Chrome and that SWAMP_CHROMIUM_BIN points at a working browser.",
          );
        }
        const measured = JSON.parse(
          new TextDecoder().decode(
            Uint8Array.from(
              atob(m[1].replace(/&#43;/g, "+")),
              (c) => c.charCodeAt(0),
            ),
          ),
        ) as { slides: PageSlide[]; findings: DeckFinding[] };
        const slides = measured.slides;
        const findings: DeckFinding[] = [];
        // Collapse duplicate per-element findings to one line per slide and check.
        const grouped = new Map<string, DeckFinding & { more: number }>();
        for (const f of measured.findings) {
          const k = `${f.slide}:${f.check}`;
          const g = grouped.get(k);
          if (g) g.more++;
          else grouped.set(k, { ...f, more: 0 });
        }
        for (const g of grouped.values()) {
          findings.push({
            slide: g.slide,
            check: g.check,
            severity: g.severity,
            detail: g.more ? `${g.detail} (+${g.more} more)` : g.detail,
          });
        }

        // Headline position: compare every slide to the deck's usual spot.
        const heads = slides.filter((s) => s.headline);
        const usual = modeOf(
          heads.map((s) => ({ top: s.headline!.top, left: s.headline!.left })),
        );
        for (const s of heads) {
          const h = s.headline!;
          if (
            usual &&
            (Math.abs(h.top - usual.top) > args.alignTolerance ||
              Math.abs(h.left - usual.left) > args.alignTolerance)
          ) {
            findings.push({
              slide: s.n,
              check: "headline-position",
              severity: "error",
              detail:
                `Headline at ${h.left},${h.top}; most slides use ${usual.left},${usual.top}`,
            });
          }
          if (h.lines > 1) {
            findings.push({
              slide: s.n,
              check: "headline-wrap",
              severity: "warning",
              detail: `Headline wraps to ${h.lines} lines`,
            });
          }
        }

        // Layout repetition, by visual layout type (where the large visual sits,
        // card rows, bullet lists) rather than exact markup, so near-identical
        // compositions built from different elements still count as repeats.
        const repeatedLayouts: { fingerprint: string; slides: number[] }[] = [];
        const byLayout = new Map<string, number[]>();
        const content = slides.filter((s) => s.headline);
        for (const s of content) {
          byLayout.set(s.layout, [...(byLayout.get(s.layout) ?? []), s.n]);
        }
        for (let i = 1; i < content.length; i++) {
          const prev = content[i - 1], cur = content[i];
          if (
            cur.n === prev.n + 1 && cur.layout === prev.layout &&
            cur.layout !== "text"
          ) {
            findings.push({
              slide: cur.n,
              check: "layout-repeat",
              severity: "warning",
              detail: `Same layout as slide ${prev.n} (${cur.layout})`,
            });
          }
        }
        for (const [lt, ns] of byLayout) {
          if (ns.length > 1) {
            repeatedLayouts.push({ fingerprint: lt, slides: ns });
          }
          if (ns.length > args.maxLayoutUses && lt !== "text") {
            findings.push({
              slide: ns[0],
              check: "layout-overuse",
              severity: "warning",
              detail: `The ${lt} layout is used on ${ns.length} slides (${
                ns.join(", ")
              })`,
            });
          }
        }

        // Phrase repetition.
        const allPhrases = repeatedPhrases(slides, args.phraseWords);
        const phrases = allPhrases.slice(0, MAX_PHRASE_FINDINGS);
        const phrasesTruncated = allPhrases.length > MAX_PHRASE_FINDINGS;
        if (phrasesTruncated) {
          context.logger.info(
            "WARNING: {total} repeated phrases found; reporting the first {max}",
            { total: allPhrases.length, max: MAX_PHRASE_FINDINGS },
          );
        }
        for (const p of phrases) {
          findings.push({
            slide: p.slides[p.slides.length - 1],
            check: "repeated-phrase",
            severity: "warning",
            detail: `"${p.phrase}" appears on slides ${p.slides.join(", ")}`,
          });
        }

        // Contact sheet (every slide) and review sheets (6 per image, larger).
        const stamp = Date.now();
        const contactSheet = await renderSlideSheet(
          html,
          deckDir,
          `${reviewDir}/${args.outputName}-contact-sheet.png`,
          {
            slideSelector: args.slideSelector,
            cols: 4,
            zoom: 0.25,
            from: 1,
            to: slides.length,
            pageWidth: args.pageWidth,
            pageHeight: args.pageHeight,
          },
        );
        const reviewSheets: string[] = [];
        for (let from = 1; from <= slides.length; from += 6) {
          const to = Math.min(slides.length, from + 5);
          const p = await renderSlideSheet(
            html,
            deckDir,
            `${reviewDir}/${args.outputName}-slides-${from}-${to}.png`,
            {
              slideSelector: args.slideSelector,
              cols: 2,
              zoom: 0.5,
              from,
              to,
              pageWidth: args.pageWidth,
              pageHeight: args.pageHeight,
            },
          );
          if (p) reviewSheets.push(p);
        }

        // Vision critique.
        const critique: {
          slide: number;
          issue: string;
          fix: string;
          severity: string;
        }[] = [];
        if (args.critique && reviewSheets.length) {
          await ensureModel(
            context.globalArgs.apiKey,
            args.model,
            context.logger,
          );
          const system =
            `You are the senior presentation designer doing the final polish pass on a slide deck before it goes to a client. The content is approved; judge only the visual design. Each image shows several slides; the red badge in each slide's bottom-right corner is its slide number (it is not part of the design).

Look for: unbalanced composition or large dead space; elements crowded together or too close to edges and the footer; inconsistent alignment of headlines, columns and card contents; text too small to read when projected; images that are too small, awkwardly cropped or competing; visual monotony between consecutive slides; anything that looks unfinished. Be specific and practical. Do not comment on the copy or suggest new content. Do not report a slide that is fine.

House layout rules (these are intentional, never report them): ${args.houseRules}

Report only problems a careful designer would definitely fix, at most one per slide, and only where you are confident from the image. Use "high" only for clear defects (overlap, clipping, text that will not be legible projected, an obviously broken or unbalanced slide); use "low" for taste.

Return ONLY a JSON array, no prose, of objects {"slide": number, "issue": string, "fix": string, "severity": "high"|"medium"|"low"}. Return [] if nothing needs fixing.`;
          for (const sheet of reviewSheets) {
            try {
              const raw = await chatCompletionVision(
                context.globalArgs.apiKey,
                args.model,
                system,
                "Review these slides.",
                [sheet],
                2000,
              );
              const items = JSON.parse(stripJsonFences(raw));
              if (Array.isArray(items)) {
                for (const it of items) {
                  if (typeof it?.slide !== "number") continue;
                  critique.push({
                    slide: it.slide,
                    issue: String(it.issue ?? ""),
                    fix: String(it.fix ?? ""),
                    severity: String(it.severity ?? "medium"),
                  });
                }
              }
            } catch (e) {
              // A sheet that was never critiqued must not read as a clean
              // pass, so the failure becomes a (waivable) warning finding.
              context.logger.info(
                "WARNING: Design critique failed for {sheet}: {err}",
                {
                  sheet,
                  err: String(e),
                },
              );
              findings.push({
                slide: 0,
                check: "design-critique-failed",
                severity: "warning",
                detail: `Critique of ${sheet.split("/").pop()} failed: ${
                  String(e).slice(0, 300)
                }`,
              });
            }
          }
          for (const c of critique) {
            findings.push({
              slide: c.slide,
              check: "design-critique",
              severity: c.severity === "high" ? "warning" : "info",
              detail: `${c.issue} Fix: ${c.fix}`,
            });
          }
        }

        // Waivers and verdict.
        const waived = (f: DeckFinding) =>
          args.waive.includes(f.check) ||
          args.waive.includes(`${f.slide}:${f.check}`);
        const rank = { info: 0, warning: 1, error: 2 } as const;
        const threshold = args.failOn === "never"
          ? 3
          : rank[args.failOn as "error" | "warning"];
        findings.sort((a, b) =>
          a.slide - b.slide || rank[b.severity] - rank[a.severity]
        );
        const blocking = findings.filter((f) =>
          !waived(f) && rank[f.severity] >= threshold
        );
        const counts = {
          error: findings.filter((f) => f.severity === "error").length,
          warning: findings.filter((f) => f.severity === "warning").length,
          info: findings.filter((f) => f.severity === "info").length,
          waived: findings.filter(waived).length,
          blocking: blocking.length,
        };
        const passed = blocking.length === 0;

        // Human-readable summary next to the sheets.
        const lines = [
          `# Deck review: ${args.htmlPath.split("/").pop()}`,
          "",
          `${
            passed ? "PASSED" : "FAILED"
          } (fail on ${args.failOn}): ${counts.blocking} blocking, ${counts.error} errors, ${counts.warning} warnings, ${counts.info} notes, ${counts.waived} waived.`,
          "",
          contactSheet
            ? `Contact sheet: ${contactSheet}`
            : "Contact sheet: not rendered",
          "",
          ...findings.map((f) =>
            `- Slide ${f.slide} [${f.severity}${
              waived(f) ? ", waived" : ""
            }] ${f.check}: ${f.detail}`
          ),
        ];
        const summaryPath = `${reviewDir}/${args.outputName}.md`;
        await Deno.writeTextFile(summaryPath, lines.join("\n") + "\n");

        context.logger.info(
          "Deck review {verdict}: {slides} slides, {blocking} blocking finding(s), {errors} error(s), {warnings} warning(s). Summary: {summary}",
          {
            verdict: passed ? "passed" : "FAILED",
            slides: slides.length,
            blocking: counts.blocking,
            errors: counts.error,
            warnings: counts.warning,
            summary: summaryPath,
          },
        );

        const handle = await context.writeResource(
          "deckReview",
          args.outputName,
          {
            deckPath: args.htmlPath,
            slideCount: slides.length,
            passed,
            failOn: args.failOn,
            counts,
            findings: findings.map((f) => ({ ...f, waived: waived(f) })),
            repeatedLayouts,
            repeatedPhrases: phrases,
            phrasesTruncated,
            contactSheet: contactSheet ?? null,
            reviewSheets,
            summaryPath,
            critiqueModel: args.critique ? args.model : null,
            reviewedAt: new Date(stamp).toISOString(),
          },
        );
        return { dataHandles: [handle] };
      },
    },
  },
};
