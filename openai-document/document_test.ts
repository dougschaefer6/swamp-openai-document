import {
  assertEquals,
  assertRejects,
  assertStringIncludes,
  assertThrows,
} from "jsr:@std/assert@1.0.13";
import {
  chatRequestBody,
  checkModel,
  chromiumSandboxFlags,
  completionText,
  deckMeasureScript,
  type DeckReviewConfig,
  decodeXmlText,
  DEFAULT_DESIGN_MODEL,
  DEFAULT_TEXT_MODEL,
  isLegacyChatModel,
  model,
  notesText,
  parseModelJson,
  REASONING_HEADROOM_TOKENS,
  replaceNotesBody,
  replaceTextInXml,
} from "./document.ts";
import { stub } from "jsr:@std/testing@1.0.16/mock";
import { z } from "npm:zod@4.3.6";
import { strFromU8, strToU8, unzipSync, zipSync } from "npm:fflate@0.8.4";

/** Swap `globalThis.fetch` for a stub returning `responses` in order. */
function mockResponses(urls: string[], responses: Response[]): () => void {
  const original = globalThis.fetch;
  let i = 0;
  globalThis.fetch = ((input: string | URL | Request) => {
    urls.push(typeof input === "string" ? input : input.toString());
    return Promise.resolve(responses[Math.min(i++, responses.length - 1)]);
  }) as typeof fetch;
  return () => {
    globalThis.fetch = original;
  };
}

// deno-lint-ignore no-explicit-any
const methods = model.methods as Record<string, any>;

Deno.test("no method defaults to a model OpenAI removes on 2027-01-14", () => {
  assertEquals(
    methods.enhance.arguments.shape.model.parse(undefined),
    DEFAULT_TEXT_MODEL,
  );
  assertEquals(
    methods.generate.arguments.shape.model.parse(undefined),
    DEFAULT_TEXT_MODEL,
  );
  for (const name of ["design", "compose", "webpageDesign", "reviewDeck"]) {
    const m = methods[name].arguments.shape.model.parse(undefined);
    assertEquals(m, DEFAULT_DESIGN_MODEL);
    assertEquals(/^gpt-4/.test(m), false, `${name} defaults to ${m}`);
  }
});

Deno.test("model argument accepts any current model ID and rejects junk", () => {
  const schema = methods.design.arguments.shape.model;
  for (
    const id of [
      "gpt-6.3-astra",
      "gpt-6-luna",
      "gpt-4o",
      "o4-mini-2025-04-16",
      "ft:gpt-6-luna:org:x:1",
    ]
  ) {
    assertEquals(schema.parse(id), id);
  }
  for (const bad of ["", "gpt 6", "../models", "gpt-6/../../x"]) {
    assertThrows(() => schema.parse(bad));
  }
});

Deno.test("legacy models keep temperature; newer ones get reasoning headroom", () => {
  assertEquals(isLegacyChatModel("gpt-4o"), true);
  assertEquals(isLegacyChatModel("gpt-4.1-mini"), true);
  assertEquals(isLegacyChatModel("gpt-6-luna"), false);
  assertEquals(isLegacyChatModel("o4-mini"), false);

  const legacy = chatRequestBody("gpt-4.1", [], 0.7, 4000);
  assertEquals(legacy.temperature, 0.7);
  assertEquals(legacy.max_completion_tokens, 4000);
  assertEquals("max_tokens" in legacy, false);

  const modern = chatRequestBody("gpt-6.1-terra", [], 0.7, 4000);
  assertEquals("temperature" in modern, false);
  assertEquals(modern.max_completion_tokens, 4000 + REASONING_HEADROOM_TOKENS);

  assertEquals(
    "max_completion_tokens" in chatRequestBody("gpt-6-luna", [], 0.5),
    false,
  );
});

Deno.test("completionText returns content and explains an empty completion", () => {
  assertEquals(
    completionText({ choices: [{ message: { content: "hi" } }] }, "m"),
    "hi",
  );
  const e = assertThrows(() =>
    completionText(
      { choices: [{ finish_reason: "length", message: { content: "" } }] },
      "gpt-6-luna",
    )
  ) as Error;
  assertStringIncludes(e.message, "whole token budget");
  assertThrows(() => completionText({ choices: [] }, "m"));
});

Deno.test("checkModel warns before a shutdown date and fails after it", async () => {
  const urls: string[] = [];
  const restore = mockResponses(urls, [
    Response.json({ id: "gpt-4o", shutdown_date: "2027-01-14" }),
    Response.json({ id: "gpt-4o", shutdown_date: "2027-01-14" }),
    Response.json({ id: "gpt-6-luna", shutdown_date: null }),
    Response.json({ id: "gpt-6-luna" }),
  ]);
  try {
    const warning = await checkModel("k", "gpt-4o", "2026-12-14");
    assertStringIncludes(warning ?? "", "2027-01-14");
    await assertRejects(
      () => checkModel("k", "gpt-4o", "2027-01-14"),
      Error,
      "was shut down on 2027-01-14",
    );
    assertEquals(await checkModel("k", "gpt-6-luna", "2026-12-14"), null);
    assertEquals(await checkModel("k", "gpt-6-luna", "2026-12-14"), null);
    assertEquals(urls[0], "https://api.openai.com/v1/models/gpt-4o");
  } finally {
    restore();
  }
});

Deno.test("checkModel fails early on an unknown model and on API errors", async () => {
  const restore = mockResponses([], [
    new Response("{}", { status: 404 }),
    new Response("bad key", { status: 401 }),
  ]);
  try {
    await assertRejects(
      () => checkModel("k", "gpt-nope"),
      Error,
      "does not offer model",
    );
    await assertRejects(() => checkModel("k", "gpt-6-luna"), Error, "401");
  } finally {
    restore();
  }
});

Deno.test("listModels stores IDs and shutdown dates, filtered and sorted", async () => {
  const restore = mockResponses([], [
    Response.json({
      data: [
        { id: "gpt-6-luna", created: 1, owned_by: "system" },
        {
          id: "gpt-4o",
          created: 2,
          owned_by: "system",
          shutdown_date: "2027-01-14",
        },
        { id: "whisper-1", created: 3, owned_by: "system" },
      ],
    }),
  ]);
  const writes: Array<
    { spec: string; name: string; data: Record<string, unknown> }
  > = [];
  try {
    await methods.listModels.execute(
      methods.listModels.arguments.parse({ filter: "gpt-" }),
      {
        globalArgs: { apiKey: "k" },
        repoDir: "/tmp",
        logger: { info: () => {}, warn: () => {} },
        writeResource: (spec: string, name: string, data: unknown) => {
          writes.push({ spec, name, data: data as Record<string, unknown> });
          return Promise.resolve({});
        },
      },
    );
  } finally {
    restore();
  }
  assertEquals(writes[0].spec, "models");
  assertEquals(writes[0].name, "models");
  assertEquals(writes[0].data.count, 2);
  assertEquals(writes[0].data.shuttingDown, 1);
  assertEquals(
    (writes[0].data.models as Array<
      { id: string; shutdownDate: string | null }
    >)
      .map((m) => [m.id, m.shutdownDate]),
    [["gpt-4o", "2027-01-14"], ["gpt-6-luna", null]],
  );
});

Deno.test("upgrade chain reaches the current version without touching globalArguments", () => {
  assertEquals(model.version, "2026.12.14.2");
  assertEquals(model.upgrades.at(-1)?.toVersion, model.version);
  const old = { apiKey: "k" };
  for (const u of model.upgrades) assertEquals(u.upgradeAttributes(old), old);
});

// ============================================================================
// Method tests: OOXML methods, HTML/PDF generation and reviewDeck, with
// `fetch` and the headless browser (`Deno.Command`) replaced by fakes.
// ============================================================================

// resolveBrowser() caches its first answer; the override makes that answer a
// fixed fake binary instead of whatever browser the host happens to have.
Deno.env.set("SWAMP_CHROMIUM_BIN", "fake-chromium");
Deno.env.delete("SWAMP_OUTPUT_COPY_DIR");

// deno-lint-ignore no-explicit-any
type Any = any;

interface FetchCall {
  url: string;
  method: string;
  headers: Record<string, string>;
  body: Any;
}

/** Replace `fetch` with `handler`, recording every request. */
function fakeFetch(handler: (call: FetchCall) => Response) {
  const original = globalThis.fetch;
  const calls: FetchCall[] = [];
  globalThis.fetch = ((input: string | URL | Request, init?: RequestInit) => {
    const call: FetchCall = {
      url: String(input),
      method: init?.method ?? "GET",
      headers: Object.fromEntries(new Headers(init?.headers).entries()),
      body: init?.body ? JSON.parse(String(init.body)) : undefined,
    };
    calls.push(call);
    return Promise.resolve(handler(call));
  }) as typeof fetch;
  return {
    calls,
    chats: () =>
      calls.filter((c) =>
        c.url === "https://api.openai.com/v1/chat/completions"
      ),
    restore: () => {
      globalThis.fetch = original;
    },
  };
}

/** OpenAI fake: every model ID exists; chat completions answer with `reply`. */
function fakeOpenAi(reply: (call: FetchCall) => string | Response) {
  return fakeFetch((call) => {
    if (call.url.startsWith("https://api.openai.com/v1/models/")) {
      return Response.json({
        id: decodeURIComponent(call.url.split("/").pop()!),
      });
    }
    if (call.url === "https://api.openai.com/v1/chat/completions") {
      const r = reply(call);
      return typeof r === "string"
        ? Response.json({
          choices: [{ finish_reason: "stop", message: { content: r } }],
        })
        : r;
    }
    return new Response("unexpected request", { status: 500 });
  });
}

interface BrowserRun {
  bin: string;
  args: string[];
  /** The instrumented deck file as it was when --dump-dom ran. */
  probe?: string;
}

/**
 * Replace `Deno.Command` with a fake headless browser. `--screenshot=` and
 * `--print-to-pdf=` outputs are written (unless `writeOutputs` is false) the
 * way Chromium would; `--dump-dom` streams `dom` back on stdout.
 */
function fakeBrowser(opts: {
  dom?: string;
  pdfPages?: number;
  pngBytes?: number;
  writeOutputs?: boolean;
  success?: boolean;
} = {}) {
  const runs: BrowserRun[] = [];
  const original = Object.getOwnPropertyDescriptor(Deno, "Command")!;
  class FakeCommand {
    #bin: string;
    #args: string[];
    constructor(bin: string, o: { args?: string[] }) {
      this.#bin = bin;
      this.#args = o.args ?? [];
    }
    spawn() {
      const args = this.#args;
      const run: BrowserRun = { bin: this.#bin, args };
      runs.push(run);
      if (args.includes("--dump-dom")) {
        run.probe = Deno.readTextFileSync(args[args.length - 1]);
        const bytes = new TextEncoder().encode(opts.dom ?? "<html></html>");
        return {
          stdout: new ReadableStream<Uint8Array>({
            start(c) {
              c.enqueue(bytes);
              c.close();
            },
          }),
          status: Promise.resolve({ success: true, code: 0, signal: null }),
          kill() {},
        };
      }
      if (opts.writeOutputs !== false) {
        for (const a of args) {
          const pdf = a.match(/^--print-to-pdf=(.+)$/);
          if (pdf) {
            Deno.writeTextFileSync(
              pdf[1],
              "%PDF-1.4\n" + "/Type /Page\n".repeat(opts.pdfPages ?? 1) +
                "/Type /Pages\n",
            );
          }
          const png = a.match(/^--screenshot=(.+)$/);
          if (png) {
            Deno.writeFileSync(png[1], new Uint8Array(opts.pngBytes ?? 2048));
          }
        }
      }
      const ok = opts.success ?? true;
      return {
        status: Promise.resolve({
          success: ok,
          code: ok ? 0 : 1,
          signal: null,
        }),
        kill() {},
      };
    }
  }
  // Deno.Command is a getter-only property on some Deno releases, so it is
  // swapped by redefining it and restored from the saved descriptor.
  Object.defineProperty(Deno, "Command", {
    value: FakeCommand,
    configurable: true,
    writable: true,
  });
  return {
    runs,
    restore: () => {
      Object.defineProperty(Deno, "Command", original);
    },
  };
}

/** A method context that records resources and log lines. */
function makeContext(repoDir: string) {
  const writes: Array<{ spec: string; name: string; data: Any }> = [];
  const infos: string[] = [];
  const warns: string[] = [];
  const fill = (msg: string, props?: Record<string, unknown>) =>
    msg.replace(/\{(\w+)\}/g, (_, k) => String(props?.[k] ?? ""));
  return {
    writes,
    infos,
    warns,
    ctx: {
      globalArgs: { apiKey: "test-key" },
      repoDir,
      logger: {
        info: (m: string, p?: Record<string, unknown>) =>
          infos.push(fill(m, p)),
        warn: (m: string, p?: Record<string, unknown>) =>
          warns.push(fill(m, p)),
      },
      writeResource: (spec: string, name: string, data: unknown) => {
        // Every write must parse against its declared resource schema with
        // no undeclared top-level keys, so CEL can read each stored field.
        // deno-lint-ignore no-explicit-any
        const resources = model.resources as Record<string, any>;
        resources[spec].schema.strict().parse(data);
        writes.push({ spec, name, data });
        return Promise.resolve({ spec, name });
      },
    },
  };
}

/** Run `fn` with a fresh temp directory that is removed afterwards. */
async function withTempDir(fn: (dir: string) => Promise<void>) {
  const dir = await Deno.makeTempDir({ prefix: "openai-document-test-" });
  try {
    await fn(dir);
  } finally {
    await Deno.remove(dir, { recursive: true });
  }
}

/** Build a .pptx: one slide per entry (first string is the title), plus notes. */
function pptxBytes(
  slides: string[][],
  notes: Record<number, string> = {},
): Uint8Array {
  const files: Record<string, Uint8Array> = {
    "[Content_Types].xml": strToU8("<Types/>"),
    "ppt/media/image1.png": new Uint8Array([1, 2, 3]),
  };
  slides.forEach((texts, i) => {
    files[`ppt/slides/slide${i + 1}.xml`] = strToU8(
      `<p:sld>${
        texts.map((t) => `<a:p><a:r><a:t>${t}</a:t></a:r></a:p>`).join("")
      }</p:sld>`,
    );
  });
  for (const [n, t] of Object.entries(notes)) {
    files[`ppt/notesSlides/notesSlide${n}.xml`] = strToU8(notesPart(
      `<a:p><a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r></a:p>`,
      Number(n),
    ));
  }
  return zipSync(files);
}

/**
 * A notes slide shaped like PowerPoint's: a slide-image placeholder, the body
 * placeholder holding `bodyParas`, and a slide-number placeholder whose text
 * is an `<a:fld type="slidenum">` field.
 */
function notesPart(bodyParas: string, slideNum: number): string {
  return `<p:notes><p:cSld><p:spTree>` +
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image"/><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr></p:sp>` +
    `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes"/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:txBody><a:bodyPr/><a:lstStyle/>${bodyParas}</p:txBody></p:sp>` +
    `<p:sp><p:nvSpPr><p:cNvPr id="4" name="Slide Number"/><p:nvPr><p:ph type="sldNum" idx="5"/></p:nvPr></p:nvSpPr><p:txBody><a:bodyPr/><a:p><a:fld id="{00000000-0000-0000-0000-000000000000}" type="slidenum"><a:t>${slideNum}</a:t></a:fld></a:p></p:txBody></p:sp>` +
    `</p:spTree></p:cSld></p:notes>`;
}

/** Build a .docx from [paragraph style or null, text] pairs. */
function docxBytes(paras: Array<[string | null, string]>): Uint8Array {
  const body = paras.map(([style, text]) =>
    `<w:p>${
      style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ""
    }<w:r><w:t>${text}</w:t></w:r></w:p>`
  ).join("");
  return zipSync({
    "[Content_Types].xml": strToU8("<Types/>"),
    "word/document.xml": strToU8(
      `<w:document><w:body>${body}</w:body></w:document>`,
    ),
  });
}

/** The single generated file under `.swamp/generated-documents`, unzipped. */
function readGenerated(repoDir: string, ext: string) {
  const dir = `${repoDir}/.swamp/generated-documents`;
  const names = [...Deno.readDirSync(dir)].map((e) => e.name).filter((n) =>
    n.endsWith(ext)
  );
  assertEquals(names.length, 1, `one ${ext} written`);
  const path = `${dir}/${names[0]}`;
  const parts = unzipSync(Deno.readFileSync(path));
  const text = (p: string) => strFromU8(parts[p]);
  return { path, parts, text };
}

/** The user message text of a recorded chat request. */
function userText(call: FetchCall): string {
  const content = call.body.messages[1].content;
  return typeof content === "string" ? content : content[0].text;
}

// ---------------------------------------------------------------- analyze

Deno.test("analyze reads pptx slides in numeric order with their speaker notes", async () => {
  await withTempDir(async (dir) => {
    const path = `${dir}/deck.pptx`;
    await Deno.writeFile(
      path,
      pptxBytes(
        Array.from(
          { length: 11 },
          (_, i) => [`Title ${i + 1}`, `Body ${i + 1}`],
        ),
        { 2: "Say hello" },
      ),
    );
    const c = makeContext(dir);
    await methods.analyze.execute(
      methods.analyze.arguments.parse({ filePath: path }),
      c.ctx,
    );
    assertEquals(c.writes.length, 1);
    const { spec, name, data } = c.writes[0];
    assertEquals([spec, name, data.fileType, data.slideCount], [
      "analysis",
      "analysis",
      "pptx",
      11,
    ]);
    const content = JSON.parse(data.content);
    assertEquals(
      content.slides.map((s: Any) => s.title).slice(8),
      ["Title 9", "Title 10", "Title 11"],
    );
    assertEquals(content.slides[1].textBlocks, ["Body 2"]);
    assertEquals(content.slides[1].speakerNotes, "Say hello");
    assertEquals(content.slides[0].speakerNotes, "");
  });
});

Deno.test("analyze groups docx paragraphs under their headings", async () => {
  await withTempDir(async (dir) => {
    const path = `${dir}/proposal.DOCX`;
    await Deno.writeFile(
      path,
      docxBytes([
        [null, "Intro text"],
        ["Heading1", "Scope"],
        [null, "Install two displays"],
        [null, "Train Alice Example"],
        ["Title", "Pricing"],
        [null, ""],
      ]),
    );
    const c = makeContext(dir);
    await methods.analyze.execute(
      methods.analyze.arguments.parse({ filePath: path, outputName: "p" }),
      c.ctx,
    );
    const data = c.writes[0].data;
    assertEquals([data.fileType, data.sectionCount, data.paragraphCount], [
      "docx",
      3,
      5,
    ]);
    const sections = JSON.parse(data.content).sections;
    assertEquals(sections.map((s: Any) => [s.heading, s.paragraphs.length]), [
      ["(start)", 1],
      ["Scope", 2],
      ["Pricing", 0],
    ]);
  });
});

Deno.test("analyze rejects other file types and a docx without a document part", async () => {
  await withTempDir(async (dir) => {
    const c = makeContext(dir);
    await assertRejects(
      () =>
        methods.analyze.execute(
          methods.analyze.arguments.parse({ filePath: `${dir}/notes.txt` }),
          c.ctx,
        ),
      Error,
      "Unsupported file type",
    );
    const broken = `${dir}/broken.docx`;
    await Deno.writeFile(
      broken,
      zipSync({ "[Content_Types].xml": strToU8("") }),
    );
    await assertRejects(
      () =>
        methods.analyze.execute(
          methods.analyze.arguments.parse({ filePath: broken }),
          c.ctx,
        ),
      Error,
      "Invalid .docx",
    );
    assertEquals(c.writes.length, 0);
  });
});

// ---------------------------------------------------------------- enhance

Deno.test("enhance rewrites docx text in place and keeps the other package parts", async () => {
  await withTempDir(async (dir) => {
    const path = `${dir}/letter.docx`;
    await Deno.writeFile(
      path,
      docxBytes([[null, "Old text"], [null, "Keep me"]]),
    );
    const api = fakeOpenAi(() =>
      '```json\n[{"original":"Old text","replacement":"New text"}]\n```'
    );
    const c = makeContext(dir);
    try {
      await methods.enhance.execute(
        methods.enhance.arguments.parse({
          filePath: path,
          instructions: "Tighten the wording",
        }),
        c.ctx,
      );
    } finally {
      api.restore();
    }
    assertEquals(
      api.calls[0].url,
      `https://api.openai.com/v1/models/${DEFAULT_TEXT_MODEL}`,
    );
    const [chat] = api.chats();
    assertEquals(chat.method, "POST");
    assertEquals(chat.headers.authorization, "Bearer test-key");
    assertEquals(chat.body.model, DEFAULT_TEXT_MODEL);
    assertEquals("temperature" in chat.body, false);
    assertEquals("max_completion_tokens" in chat.body, false);
    assertStringIncludes(userText(chat), "[0] Old text\n[1] Keep me");
    assertStringIncludes(userText(chat), "INSTRUCTIONS: Tighten the wording");

    const out = readGenerated(dir, ".docx");
    const xml = out.text("word/document.xml");
    assertStringIncludes(xml, "<w:t>New text</w:t>");
    assertStringIncludes(xml, "<w:t>Keep me</w:t>");
    assertEquals(xml.includes("Old text"), false);
    assertEquals("[Content_Types].xml" in out.parts, true);
    assertEquals(c.writes[0].spec, "document");
    assertEquals(c.writes[0].data, {
      sourceFile: path,
      outputFile: out.path,
      fileType: "docx",
      instructions: "Tighten the wording",
      model: DEFAULT_TEXT_MODEL,
      replacementsRequested: 1,
      replacementsApplied: 1,
    });
  });
});

Deno.test("enhance edits only the pptx slide each replacement names", async () => {
  await withTempDir(async (dir) => {
    const path = `${dir}/deck.pptx`;
    await Deno.writeFile(
      path,
      pptxBytes([["Title A", "Body A"], ["Title B", "Body B"]]),
    );
    const api = fakeOpenAi(() =>
      JSON.stringify([
        { slide: 2, original: "Body B", replacement: "Body B2" },
        { slide: 9, original: "Title A", replacement: "ignored" },
      ])
    );
    const c = makeContext(dir);
    try {
      await methods.enhance.execute(
        methods.enhance.arguments.parse({
          filePath: path,
          instructions: "Shorten",
          model: "gpt-4.1",
        }),
        c.ctx,
      );
    } finally {
      api.restore();
    }
    const [chat] = api.chats();
    assertEquals(chat.body.temperature, 0.7);
    assertStringIncludes(
      userText(chat),
      'Slide 1: Title: "Title A"\nContent: Body A',
    );
    const out = readGenerated(dir, ".pptx");
    assertStringIncludes(
      out.text("ppt/slides/slide2.xml"),
      "<a:t>Body B2</a:t>",
    );
    assertStringIncludes(
      out.text("ppt/slides/slide1.xml"),
      "<a:t>Title A</a:t>",
    );
    assertEquals(out.parts["ppt/media/image1.png"], new Uint8Array([1, 2, 3]));
    assertEquals(c.writes[0].data.fileType, "pptx");
  });
});

Deno.test("enhance stops at the model check and writes nothing for an unknown model", async () => {
  await withTempDir(async (dir) => {
    const path = `${dir}/letter.docx`;
    await Deno.writeFile(path, docxBytes([[null, "Old text"]]));
    const api = fakeFetch(() => new Response("{}", { status: 404 }));
    const c = makeContext(dir);
    try {
      await assertRejects(
        () =>
          methods.enhance.execute(
            methods.enhance.arguments.parse({
              filePath: path,
              instructions: "x",
              model: "gpt-nope",
            }),
            c.ctx,
          ),
        Error,
        "does not offer model",
      );
    } finally {
      api.restore();
    }
    assertEquals(api.calls.length, 1);
    assertEquals(c.writes.length, 0);
    await assertRejects(() => Deno.stat(`${dir}/.swamp/generated-documents`));
  });
});

// ---------------------------------------------------------------- generate

Deno.test("generate fills pptx placeholders using the template structure and context", async () => {
  await withTempDir(async (dir) => {
    const path = `${dir}/template.pptx`;
    await Deno.writeFile(path, pptxBytes([["{{title}}", "{{body}}"]]));
    const api = fakeOpenAi(() =>
      '[{"slide":1,"original":"{{title}}","replacement":"Acme Launch"}]'
    );
    const c = makeContext(dir);
    try {
      await methods.generate.execute(
        methods.generate.arguments.parse({
          templatePath: path,
          instructions: "Launch deck",
          context: "Acme has 6 offices",
        }),
        c.ctx,
      );
    } finally {
      api.restore();
    }
    const text = userText(api.chats()[0]);
    assertStringIncludes(
      text,
      'TEMPLATE:\nSlide 1: Title: "{{title}}", Content: ["{{body}}"]',
    );
    assertStringIncludes(text, "CONTEXT:\nAcme has 6 offices");
    const slide = readGenerated(dir, ".pptx").text("ppt/slides/slide1.xml");
    assertStringIncludes(slide, "<a:t>Acme Launch</a:t>");
    assertStringIncludes(slide, "<a:t>{{body}}</a:t>");
    assertEquals(c.writes[0].data.sourceFile, path);
  });
});

Deno.test("generate surfaces an OpenAI error status and writes nothing", async () => {
  await withTempDir(async (dir) => {
    const path = `${dir}/template.docx`;
    await Deno.writeFile(path, docxBytes([[null, "{{name}}"]]));
    const api = fakeOpenAi(() => new Response("overloaded", { status: 503 }));
    const c = makeContext(dir);
    try {
      await assertRejects(
        () =>
          methods.generate.execute(
            methods.generate.arguments.parse({
              templatePath: path,
              instructions: "x",
            }),
            c.ctx,
          ),
        Error,
        "OpenAI API error (503): overloaded",
      );
    } finally {
      api.restore();
    }
    assertEquals(c.writes.length, 0);
  });
});

// ---------------------------------------------------------------- compose

Deno.test("compose applies the slide plan and speaker notes to the template", async () => {
  await withTempDir(async (dir) => {
    const path = `${dir}/theme.pptx`;
    await Deno.writeFile(
      path,
      pptxBytes([["Old title", "Old body"], ["Second", "More"]], {
        1: "Old notes",
      }),
    );
    const plan = [
      {
        slide: 1,
        replacements: [
          { original: "Old title", replacement: "Acme Q3 Plan" },
          { original: "Old body", replacement: "" },
        ],
        speakerNotes: "Open with the goal.",
      },
      {
        slide: 2,
        replacements: [{ original: "More", replacement: "Next steps" }],
      },
    ];
    const api = fakeOpenAi(() => "```json\n" + JSON.stringify(plan) + "\n```");
    const c = makeContext(dir);
    try {
      await methods.compose.execute(
        methods.compose.arguments.parse({
          outline: "Goals\nNext steps",
          templatePath: path,
          tone: "executive briefing",
        }),
        c.ctx,
      );
    } finally {
      api.restore();
    }
    const [chat] = api.chats();
    assertEquals(chat.body.model, DEFAULT_DESIGN_MODEL);
    assertEquals(
      chat.body.max_completion_tokens,
      12000 + REASONING_HEADROOM_TOKENS,
    );
    assertStringIncludes(userText(chat), "TONE: executive briefing");
    assertEquals(userText(chat).includes("Speaker notes: omit"), false);
    const out = readGenerated(dir, ".pptx");
    const s1 = out.text("ppt/slides/slide1.xml");
    assertStringIncludes(s1, "<a:t>Acme Q3 Plan</a:t>");
    assertStringIncludes(s1, "<a:t>Old body</a:t>");
    assertStringIncludes(
      out.text("ppt/slides/slide2.xml"),
      "<a:t>Next steps</a:t>",
    );
    assertStringIncludes(
      out.text("ppt/notesSlides/notesSlide1.xml"),
      "<a:t>Open with the goal.</a:t>",
    );
    assertEquals(c.writes[0].data.instructions, "Goals\nNext steps");
    assertEquals(c.writes[0].data.fileType, "pptx");
  });
});

Deno.test("compose leaves notes alone when speaker notes are off", async () => {
  await withTempDir(async (dir) => {
    const path = `${dir}/theme.pptx`;
    await Deno.writeFile(path, pptxBytes([["Old title"]], { 1: "Old notes" }));
    const api = fakeOpenAi(() =>
      JSON.stringify([{ slide: 1, replacements: [], speakerNotes: "New" }])
    );
    const c = makeContext(dir);
    try {
      await methods.compose.execute(
        methods.compose.arguments.parse({
          outline: "x",
          templatePath: path,
          includeSpeakerNotes: false,
        }),
        c.ctx,
      );
    } finally {
      api.restore();
    }
    assertStringIncludes(userText(api.chats()[0]), "Speaker notes: omit");
    assertStringIncludes(
      readGenerated(dir, ".pptx").text("ppt/notesSlides/notesSlide1.xml"),
      "<a:t>Old notes</a:t>",
    );
  });
});

Deno.test("compose refuses a template with no slides before calling chat", async () => {
  await withTempDir(async (dir) => {
    const path = `${dir}/empty.pptx`;
    await Deno.writeFile(path, pptxBytes([]));
    const api = fakeOpenAi(() => "[]");
    try {
      await assertRejects(
        () =>
          methods.compose.execute(
            methods.compose.arguments.parse({
              outline: "x",
              templatePath: path,
            }),
            makeContext(dir).ctx,
          ),
        Error,
        "contains no slides",
      );
    } finally {
      api.restore();
    }
    assertEquals(api.chats().length, 0);
  });
});

// ---------------------------------------------------------------- design (PDF)

Deno.test("design builds the prompt from a source docx and renders the PDF", async () => {
  await withTempDir(async (dir) => {
    const source = `${dir}/old.docx`;
    await Deno.writeFile(
      source,
      docxBytes([[null, "Intro text"], ["Heading1", "Scope"], [
        null,
        "Install two displays",
      ]]),
    );
    const api = fakeOpenAi(() =>
      "```html\n<!DOCTYPE html><html><body>Acme</body></html>\n```"
    );
    const browser = fakeBrowser();
    const c = makeContext(dir);
    try {
      await methods.design.execute(
        methods.design.arguments.parse({
          instructions: "Acme proposal",
          contentSource: source,
          context: "Prepared for Bob Example",
        }),
        c.ctx,
      );
    } finally {
      browser.restore();
      api.restore();
    }
    const [chat] = api.chats();
    assertEquals(
      chat.body.max_completion_tokens,
      16000 + REASONING_HEADROOM_TOKENS,
    );
    const text = userText(chat);
    assertStringIncludes(text, "DESIGN INSTRUCTIONS: Acme proposal");
    assertStringIncludes(text, "ADDITIONAL CONTEXT:\nPrepared for Bob Example");
    assertStringIncludes(
      text,
      "Intro text\n\n## Scope\n\nInstall two displays",
    );

    const data = c.writes[0].data;
    assertEquals([data.fileType, data.sourceFile, data.model], [
      "pdf",
      source,
      DEFAULT_DESIGN_MODEL,
    ]);
    const htmlPath = data.outputFile.replace(/\.pdf$/, ".html");
    assertEquals(
      await Deno.readTextFile(htmlPath),
      "<!DOCTYPE html><html><body>Acme</body></html>",
    );
    assertEquals(browser.runs.length, 1);
    const run = browser.runs[0];
    assertEquals(run.bin, "fake-chromium");
    assertEquals(run.args.includes(`--print-to-pdf=${data.outputFile}`), true);
    assertEquals(run.args.at(-1), htmlPath);
  });
});

Deno.test("design trusts the PDF file over the browser exit code", async () => {
  // Each run gets its own repo directory so one run's PDF cannot satisfy the other.
  await withTempDir(async (root) => {
    let n = 0;
    const run = async (opts: { writeOutputs: boolean }) => {
      const dir = `${root}/run-${n++}`;
      const api = fakeOpenAi(() => "<html></html>");
      const browser = fakeBrowser({ success: false, ...opts });
      const c = makeContext(dir);
      try {
        await methods.design.execute(
          methods.design.arguments.parse({ instructions: "x" }),
          c.ctx,
        );
      } finally {
        browser.restore();
        api.restore();
      }
      return c;
    };
    const written = await run({ writeOutputs: true });
    assertEquals(written.writes.length, 1);
    assertEquals(
      written.infos.some((m) => m.includes("non-zero but the PDF was created")),
      true,
    );
    await assertRejects(
      () => run({ writeOutputs: false }),
      Error,
      "PDF rendering failed",
    );
  });
});

// ---------------------------------------------------------------- webpageDesign

Deno.test("webpageDesign runs the deck pipeline: fonts, inlined assets, guards and preflight", async () => {
  await withTempDir(async (dir) => {
    const ref = `${dir}/ref.png`;
    await Deno.writeFile(ref, new Uint8Array([137, 80, 78, 71]));
    const font = `${dir}/sans.woff2`;
    await Deno.writeFile(font, new Uint8Array([1, 2, 3, 4]));
    await Deno.writeTextFile(
      `${dir}/logo.svg`,
      '<svg viewBox="0 0 120 40"></svg>',
    );
    const missing = `${dir}/missing.png`;
    const page =
      `<!DOCTYPE html><html><head><title>t</title></head><body><section class="slide"><img src="${dir}/logo.svg"></section><section class="slide"><img src="${missing}"></section></body></html>`;
    const api = fakeOpenAi(() => "```html\n" + page + "\n```");
    const browser = fakeBrowser({ pdfPages: 3 });
    const c = makeContext(dir);
    try {
      await methods.webpageDesign.execute(
        methods.webpageDesign.arguments.parse({
          brief: "Acme product launch",
          references: [ref],
          fontFiles: [{ family: "Placeholder Sans", path: font }],
          inlineLocalAssets: true,
          deckContract: true,
          renderPreview: true,
        }),
        c.ctx,
      );
    } finally {
      browser.restore();
      api.restore();
    }
    const [chat] = api.chats();
    assertEquals(
      chat.body.max_completion_tokens,
      16000 + REASONING_HEADROOM_TOKENS,
    );
    const parts = chat.body.messages[1].content;
    assertStringIncludes(parts[0].text, "DECK CONTRACT");
    assertStringIncludes(parts[0].text, "'Placeholder Sans'");
    assertEquals(parts[1].image_url.detail, "high");
    assertEquals(parts[1].image_url.url, "data:image/png;base64,iVBORw==");

    const data = c.writes[0].data;
    assertEquals(data.fileType, "html");
    assertEquals(data.embeddedFonts, ["Placeholder Sans"]);
    assertEquals(data.inlinedAssets, 1);
    assertEquals(data.preflight, {
      slideCount: 2,
      pdfPages: 3,
      pageCountMatch: false,
      missingAssets: [missing],
    });
    const html = await Deno.readTextFile(data.outputFile);
    assertStringIncludes(html, "@font-face { font-family: 'Placeholder Sans'");
    assertStringIncludes(html, "data:font/woff2;base64,AQIDBA==");
    assertStringIncludes(html, 'data-injected="deck-guards"');
    assertStringIncludes(html, "section.slide { width: 1280px; height: 720px;");
    assertEquals(html.includes(`${dir}/logo.svg`), false);
    assertStringIncludes(html, missing);
    const svg = atob(html.match(/data:image\/svg\+xml;base64,([^"]+)/)![1]);
    assertStringIncludes(svg, '<svg width="120" height="40" viewBox');

    assertEquals(browser.runs.length, 2);
    for (const run of browser.runs) {
      assertEquals(run.args.at(-1), data.outputFile);
    }
    assertEquals(
      c.infos.some((w) =>
        w.includes("WARNING: Deck preflight FAILED: 2 slides but 3 PDF pages")
      ),
      true,
    );
    assertEquals(
      c.infos.some((w) =>
        w.startsWith(
          "WARNING: HTML references 1 local asset(s) that do not exist",
        )
      ),
      true,
    );
  });
});

Deno.test("webpageDesign passes image URLs through and screenshots page URLs", async () => {
  await withTempDir(async (dir) => {
    const api = fakeOpenAi(() => "<html></html>");
    const browser = fakeBrowser();
    const c = makeContext(dir);
    try {
      await methods.webpageDesign.execute(
        methods.webpageDesign.arguments.parse({
          brief: "x",
          references: [
            "https://example.com/assets/hero.png?v=2",
            "https://example.com/",
          ],
        }),
        c.ctx,
      );
    } finally {
      browser.restore();
      api.restore();
    }
    const parts = api.chats()[0].body.messages[1].content;
    assertEquals(
      parts[1].image_url.url,
      "https://example.com/assets/hero.png?v=2",
    );
    assertStringIncludes(parts[2].image_url.url, "data:image/png;base64,");
    assertEquals(browser.runs.length, 1);
    assertEquals(browser.runs[0].args.at(-1), "https://example.com/");
    assertEquals(
      browser.runs[0].args.some((a) => a.startsWith("--screenshot=")),
      true,
    );
    assertEquals(c.writes[0].data.preflight, undefined);
  });
});

Deno.test("webpageDesign fails on an empty page screenshot before calling chat", async () => {
  await withTempDir(async (dir) => {
    const api = fakeOpenAi(() => "<html></html>");
    const browser = fakeBrowser({ pngBytes: 10 });
    try {
      await assertRejects(
        () =>
          methods.webpageDesign.execute(
            methods.webpageDesign.arguments.parse({
              brief: "x",
              references: ["https://example.com/"],
            }),
            makeContext(dir).ctx,
          ),
        Error,
        "was empty (10 bytes)",
      );
    } finally {
      browser.restore();
      api.restore();
    }
    assertEquals(api.chats().length, 0);
  });
});

// ---------------------------------------------------------------- reviewDeck

type Rect = { left: number; top: number; width: number; height: number };

/** Just enough of a DOM element for the in-page deck measurement script. */
class FakeEl {
  tagName: string;
  className: string;
  children: FakeEl[] = [];
  parent: FakeEl | null = null;
  ownText: string;
  rect: Rect;
  style: Record<string, string>;
  scrollHeight: number;
  clientHeight: number;
  attrs: Record<string, string> = {};
  #opts: Any;
  constructor(
    tag: string,
    opts: {
      cls?: string;
      text?: string;
      rect?: Rect;
      style?: Record<string, string>;
      scrollHeight?: number;
      clientHeight?: number;
    } = {},
    kids: FakeEl[] = [],
  ) {
    this.#opts = { tag, opts };
    this.tagName = tag === "svg" ? "svg" : tag.toUpperCase();
    this.className = opts.cls ?? "";
    this.ownText = opts.text ?? "";
    this.rect = opts.rect ?? { left: 0, top: 0, width: 0, height: 0 };
    this.style = {
      display: "block",
      visibility: "visible",
      overflow: "visible",
      overflowY: "visible",
      flexDirection: "row",
      lineHeight: "normal",
      backgroundColor: "rgba(0, 0, 0, 0)",
      borderTopWidth: "0px",
      borderRightWidth: "0px",
      borderBottomWidth: "0px",
      borderLeftWidth: "0px",
      ...opts.style,
    };
    this.scrollHeight = opts.scrollHeight ?? 0;
    this.clientHeight = opts.clientHeight ?? 0;
    for (const k of kids) {
      k.parent = this;
      this.children.push(k);
    }
  }
  get textContent(): string {
    return [this.ownText, ...this.children.map((c) => c.textContent)]
      .filter(Boolean).join(" ");
  }
  get innerText(): string {
    return this.textContent;
  }
  getBoundingClientRect() {
    const r = this.rect;
    return { ...r, right: r.left + r.width, bottom: r.top + r.height };
  }
  matches(sel: string): boolean {
    return sel.split(",").some((s) => matchSelector(this, s.trim()));
  }
  querySelectorAll(sel: string): FakeEl[] {
    const out: FakeEl[] = [];
    const walk = (e: FakeEl) => {
      for (const c of e.children) {
        if (c.matches(sel)) out.push(c);
        walk(c);
      }
    };
    walk(this);
    return out;
  }
  querySelector(sel: string): FakeEl | null {
    return this.querySelectorAll(sel)[0] ?? null;
  }
  closest(sel: string): FakeEl | null {
    if (this.matches(sel)) return this;
    return this.parent ? this.parent.closest(sel) : null;
  }
  cloneNode(): FakeEl {
    return new FakeEl(
      this.#opts.tag,
      this.#opts.opts,
      this.children.map((c) => c.cloneNode()),
    );
  }
  remove() {
    if (this.parent) {
      this.parent.children = this.parent.children.filter((c) => c !== this);
    }
  }
  setAttribute(k: string, v: string) {
    this.attrs[k] = v;
  }
}

/** Match `*`, `tag`, `.cls`, `tag.cls` and a two-part descendant selector. */
function matchSelector(e: FakeEl, sel: string): boolean {
  const compound = (el: FakeEl, s: string) => {
    if (s === "*") return true;
    const [tag, ...classes] = s.split(".");
    if (tag && el.tagName.toLowerCase() !== tag.toLowerCase()) return false;
    const mine = el.className.split(/\s+/);
    return classes.every((c) => mine.includes(c));
  };
  const parts = sel.split(/\s+/);
  if (!compound(e, parts[parts.length - 1])) return false;
  if (parts.length === 1) return true;
  for (let a = e.parent; a; a = a.parent) {
    if (compound(a, parts[0])) return true;
  }
  return false;
}

const REVIEW_CFG: DeckReviewConfig = {
  slideSelector: "section.slide",
  contentSelector: ".content",
  headlineSelector: "h2",
  footerSelector: ".footer",
  excludeSelector: ".footer,.bar,.tab,.stripe",
  footerGap: 8,
  alignTolerance: 4,
};

Deno.test("the in-page measurement script reports slide geometry and layout findings", () => {
  const r = (left: number, top: number, width: number, height: number) => ({
    left,
    top,
    width,
    height,
  });
  const white = { backgroundColor: "rgb(255, 255, 255)" };
  const slide1 = new FakeEl("section", {
    cls: "slide",
    rect: r(0, 0, 1280, 720),
  }, [
    new FakeEl("div", { cls: "content", rect: r(80, 60, 1120, 560) }, [
      new FakeEl("h2", {
        text: "Quarterly results overview",
        rect: r(80, 80, 600, 50),
      }),
      new FakeEl("p", {
        text: "Revenue grew — strongly",
        rect: r(80, 160, 500, 40),
      }),
      new FakeEl("img", { rect: r(900, 200, 400, 300) }),
    ]),
    new FakeEl("div", {
      cls: "footer",
      text: "Acme confidential",
      rect: r(0, 680, 1280, 40),
    }),
  ]);
  const card = (left: number, headTop: number, label: string) =>
    new FakeEl("div", {
      cls: "card",
      rect: r(left, 930, 300, 220),
      style: white,
    }, [
      new FakeEl("h3", { text: label, rect: r(left + 10, headTop, 200, 30) }),
    ]);
  const slide2 = new FakeEl("section", {
    cls: "slide",
    rect: r(0, 720, 1280, 720),
  }, [
    new FakeEl("div", { cls: "content", rect: r(80, 780, 1120, 560) }, [
      new FakeEl("h2", {
        text: "Three ways we help",
        rect: r(80, 800, 600, 100),
        style: { lineHeight: "50px" },
      }),
      new FakeEl("div", {
        cls: "cards",
        rect: r(80, 920, 1000, 250),
        style: { display: "grid" },
      }, [
        card(80, 940, "Plan"),
        card(400, 940, "Build"),
        card(720, 950, "Run"),
      ]),
      new FakeEl("div", {
        cls: "clip",
        rect: r(80, 1200, 600, 100),
        style: { overflow: "hidden" },
        scrollHeight: 300,
        clientHeight: 100,
      }, [
        new FakeEl("p", { text: "Clipped text", rect: r(80, 1210, 500, 30) }),
      ]),
      new FakeEl("p", { text: "Last line", rect: r(80, 1370, 600, 30) }),
    ]),
    new FakeEl("div", { cls: "footer", rect: r(0, 1400, 1280, 40) }),
  ]);
  const root = new FakeEl("html", {}, [
    new FakeEl("body", {}, [slide1, slide2]),
  ]);
  const document = {
    readyState: "complete",
    documentElement: root,
    querySelectorAll: (s: string) => root.querySelectorAll(s),
  };
  const js = deckMeasureScript(REVIEW_CFG)
    .replace(/^<script>/, "")
    .replace(/<\/script>$/, "");
  new Function("document", "window", "getComputedStyle", js)(
    document,
    { addEventListener() {} },
    (el: FakeEl) => el.style,
  );
  const encoded = root.attrs["data-deck-review"];
  const out = JSON.parse(
    new TextDecoder().decode(
      Uint8Array.from(atob(encoded), (c) => c.charCodeAt(0)),
    ),
  );

  assertEquals(out.slides.map((s: Any) => [s.n, s.layout, s.headline]), [
    [1, "visual-right", { top: 80, left: 80, lines: 1 }],
    [2, "card-row", { top: 80, left: 80, lines: 2 }],
  ]);
  assertEquals(
    out.slides[0].text,
    "Quarterly results overview Revenue grew — strongly",
  );
  assertEquals(out.slides[0].text.includes("Acme confidential"), false);
  assertEquals(
    out.findings.map((f: Any) => `${f.slide}:${f.check}:${f.severity}`).sort(),
    [
      "1:em-dash:error",
      "1:right-margin:error",
      "2:footer-clearance:error",
      "2:overflow:error",
      "2:row-alignment:warning",
    ],
  );
  const detail = (check: string) =>
    out.findings.find((f: Any) => f.check === check).detail;
  assertEquals(detail("right-margin"), "img runs 100px past the right margin");
  assertStringIncludes(detail("overflow"), "clips 200px of content");
  assertStringIncludes(detail("row-alignment"), "offset by 10px");
  assertStringIncludes(
    detail("footer-clearance"),
    'p "Last line" ends 0px from the footer',
  );
});

/** A --dump-dom result carrying `measured` the way the page script encodes it. */
function measuredDom(measured: unknown): string {
  const bytes = new TextEncoder().encode(JSON.stringify(measured));
  const b64 = btoa(String.fromCharCode(...bytes));
  return `<html data-deck-review="${b64}"><head></head><body></body></html>`;
}

const head = (top: number, lines = 1) => ({ top, left: 80, lines });

Deno.test("reviewDeck combines measurements, repetition checks, critique and waivers", async () => {
  await withTempDir(async (dir) => {
    const deck = `${dir}/deck.html`;
    await Deno.writeTextFile(
      deck,
      "<html><body><section class='slide'></section></body></html>",
    );
    const browser = fakeBrowser({
      dom: measuredDom({
        slides: [
          {
            n: 1,
            fingerprint: "a",
            layout: "text",
            text: "Acme builds secure hybrid meeting rooms everywhere",
            headline: head(40),
          },
          {
            n: 2,
            fingerprint: "b",
            layout: "card-row",
            text: "Plan build run",
            headline: head(40),
          },
          {
            n: 3,
            fingerprint: "b",
            layout: "card-row",
            text: "We deliver secure hybrid meeting rooms fast",
            headline: head(40, 2),
          },
          {
            n: 4,
            fingerprint: "c",
            layout: "visual-right",
            text: "Contact Alice Example",
            headline: head(90),
          },
        ],
        findings: [
          {
            slide: 2,
            check: "right-margin",
            severity: "error",
            detail: "img runs 12px past the right margin",
          },
          {
            slide: 2,
            check: "right-margin",
            severity: "error",
            detail: "p runs 4px past the right margin",
          },
        ],
      }),
    });
    const api = fakeOpenAi(() =>
      '```json\n[{"slide":2,"issue":"Cards crowd the footer.","fix":"Reduce card height.","severity":"high"},{"slide":"x"}]\n```'
    );
    const c = makeContext(dir);
    try {
      await methods.reviewDeck.execute(
        methods.reviewDeck.arguments.parse({
          htmlPath: deck,
          houseRules: "Logos sit top-right.",
          waive: ["3:layout-repeat", "repeated-phrase"],
        }),
        c.ctx,
      );
    } finally {
      browser.restore();
      api.restore();
    }

    // The probe the browser measured carries the script just before </body>,
    // and it is removed afterwards along with the sheet pages.
    const probe = browser.runs[0].probe!;
    assertStringIncludes(probe, '"slideSelector":"section.slide"');
    assertEquals(
      probe.indexOf("<script>") < probe.lastIndexOf("</body>"),
      true,
    );
    assertEquals(
      [...Deno.readDirSync(dir)].map((e) => e.name).sort(),
      ["deck.html", "review"],
    );
    const review = `${dir}/review`;
    assertEquals(browser.runs.length, 3);
    assertEquals(
      browser.runs[1].args.includes(
        `--screenshot=${review}/deck-review-contact-sheet.png`,
      ),
      true,
    );
    assertEquals(
      browser.runs[2].args.includes(
        `--screenshot=${review}/deck-review-slides-1-4.png`,
      ),
      true,
    );

    const [chat] = api.chats();
    assertStringIncludes(chat.body.messages[0].content, "Logos sit top-right.");
    assertStringIncludes(
      chat.body.messages[1].content[1].image_url.url,
      "data:image/png;base64,",
    );

    const data = c.writes[0].data;
    assertEquals(c.writes[0].spec, "deckReview");
    assertEquals(
      data.findings.map((f: Any) =>
        `${f.slide}:${f.check}:${f.severity}:${f.waived}`
      ),
      [
        "2:right-margin:error:false",
        "2:design-critique:warning:false",
        "3:headline-wrap:warning:false",
        "3:layout-repeat:warning:true",
        "3:repeated-phrase:warning:true",
        "4:headline-position:error:false",
      ],
    );
    assertEquals(
      data.findings[0].detail,
      "img runs 12px past the right margin (+1 more)",
    );
    assertEquals(data.counts, {
      error: 2,
      warning: 4,
      info: 0,
      waived: 2,
      blocking: 4,
    });
    assertEquals(data.passed, false);
    assertEquals(data.slideCount, 4);
    assertEquals(data.repeatedPhrases, [{
      phrase: "secure hybrid meeting rooms",
      slides: [1, 3],
    }]);
    assertEquals(data.repeatedLayouts, [{
      fingerprint: "card-row",
      slides: [2, 3],
    }]);
    assertEquals(data.contactSheet, `${review}/deck-review-contact-sheet.png`);
    assertEquals(data.reviewSheets, [`${review}/deck-review-slides-1-4.png`]);
    assertEquals(data.critiqueModel, DEFAULT_DESIGN_MODEL);
    const summary = await Deno.readTextFile(data.summaryPath);
    assertStringIncludes(summary, "FAILED (fail on warning): 4 blocking");
    assertStringIncludes(summary, "- Slide 3 [warning, waived] layout-repeat");
  });
});

Deno.test("reviewDeck makes no OpenAI call with critique off and honours failOn never", async () => {
  await withTempDir(async (dir) => {
    const deck = `${dir}/deck.html`;
    await Deno.writeTextFile(deck, "<html><body></body></html>");
    const browser = fakeBrowser({
      dom: measuredDom({
        slides: [{
          n: 1,
          fingerprint: "a",
          layout: "text",
          text: "Only slide",
          headline: head(40, 3),
        }],
        findings: [],
      }),
    });
    const api = fakeFetch(() =>
      new Response("no network in tests", { status: 500 })
    );
    const c = makeContext(dir);
    try {
      await methods.reviewDeck.execute(
        methods.reviewDeck.arguments.parse({
          htmlPath: deck,
          critique: false,
          failOn: "never",
          reviewDir: `${dir}/out`,
        }),
        c.ctx,
      );
    } finally {
      browser.restore();
      api.restore();
    }
    assertEquals(api.calls.length, 0);
    const data = c.writes[0].data;
    assertEquals([data.passed, data.counts.warning, data.critiqueModel], [
      true,
      1,
      null,
    ]);
    assertStringIncludes(data.summaryPath, `${dir}/out/`);
  });
});

Deno.test("reviewDeck records a failed critique as a warning instead of a clean pass", async () => {
  await withTempDir(async (dir) => {
    const deck = `${dir}/deck.html`;
    await Deno.writeTextFile(deck, "<html><body></body></html>");
    const browser = fakeBrowser({
      dom: measuredDom({
        slides: [{
          n: 1,
          fingerprint: "a",
          layout: "text",
          text: "Only slide",
          headline: head(40),
        }],
        findings: [],
      }),
    });
    const api = fakeOpenAi(() => new Response("server error", { status: 500 }));
    const c = makeContext(dir);
    try {
      await methods.reviewDeck.execute(
        methods.reviewDeck.arguments.parse({ htmlPath: deck, failOn: "error" }),
        c.ctx,
      );
    } finally {
      browser.restore();
      api.restore();
    }
    const data = c.writes[0].data;
    assertEquals(
      data.findings.map((f: Any) => [f.slide, f.check, f.severity]),
      [
        [0, "design-critique-failed", "warning"],
      ],
    );
    assertStringIncludes(
      data.findings[0].detail,
      "OpenAI vision API error (500)",
    );
    assertEquals(data.passed, true);
    assertEquals(
      c.infos.some((w) => w.startsWith("WARNING: Design critique failed")),
      true,
    );
  });
});

Deno.test("reviewDeck fails loudly when the browser returns no measurements", async () => {
  await withTempDir(async (dir) => {
    const deck = `${dir}/deck.html`;
    await Deno.writeTextFile(deck, "no body tag");
    const browser = fakeBrowser({ dom: "<html><body></body></html>" });
    const c = makeContext(dir);
    try {
      await assertRejects(
        () =>
          methods.reviewDeck.execute(
            methods.reviewDeck.arguments.parse({ htmlPath: deck }),
            c.ctx,
          ),
        Error,
        "produced no measurements",
      );
    } finally {
      browser.restore();
    }
    // Without a </body> the script is appended to the end of the document.
    assertEquals(
      browser.runs[0].probe!.startsWith("no body tag<script>"),
      true,
    );
    assertEquals(c.writes.length, 0);
    assertEquals(
      [...Deno.readDirSync(dir)].map((e) => e.name).sort(),
      ["deck.html", "review"],
    );
  });
});

// ============================================================================
// Release-gate fixes: XML escaping, model JSON validation, replacement
// accounting, file-type checks, resource schemas and the Chromium sandbox.
// These use `stub()` for fetch, Deno.uid and Deno.Command.
// ============================================================================

/** Stub `fetch` with an OpenAI fake whose chat completions reply `reply`. */
function stubOpenAi(reply: string) {
  const calls: string[] = [];
  const s = stub(
    globalThis,
    "fetch",
    (input: string | URL | Request) => {
      const url = String(input);
      calls.push(url);
      if (url.startsWith("https://api.openai.com/v1/models/")) {
        return Promise.resolve(
          Response.json({ id: decodeURIComponent(url.split("/").pop()!) }),
        );
      }
      return Promise.resolve(Response.json({
        choices: [{ finish_reason: "stop", message: { content: reply } }],
      }));
    },
  );
  return {
    calls,
    chats: () => calls.filter((u) => u.endsWith("/chat/completions")),
    restore: () => s.restore(),
  };
}

/** True when every `&` in `xml` starts a well-formed entity reference. */
function entitiesWellFormed(xml: string): boolean {
  return !/&(?!(?:amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);)/.test(xml);
}

/** The text of every `<tag>` run, decoded. */
function runTexts(xml: string, tag: string): string[] {
  return [...xml.matchAll(new RegExp(`<${tag}>([^<]*)</${tag}>`, "g"))].map(
    (m) => decodeXmlText(m[1]),
  );
}

Deno.test("replaceTextInXml escapes the replacement and keeps $ patterns literal", () => {
  const xml =
    `<a:p><a:r><a:t>Price</a:t></a:r><a:r><a:t xml:space="preserve">AT&amp;T</a:t></a:r></a:p>`;
  const tricky = 'Fee: $100/mo, $& and $1 for AT&T <now> "q"';
  const r = replaceTextInXml(
    xml,
    "a:t",
    new Map([["Price", tricky], ["AT&T", "Acme & Co"]]),
  );
  assertEquals(r.applied, 2);
  assertEquals(entitiesWellFormed(r.xml), true);
  assertEquals(r.xml.includes("<now>"), false);
  assertStringIncludes(
    r.xml,
    "<a:t>Fee: $100/mo, $&amp; and $1 for AT&amp;T &lt;now&gt; &quot;q&quot;</a:t>",
  );
  assertStringIncludes(
    r.xml,
    '<a:t xml:space="preserve">Acme &amp; Co</a:t>',
  );
  assertEquals(runTexts(r.xml, "a:t")[0], tricky);
  // An original echoed in escaped form matches too, and an already-escaped
  // replacement is not escaped twice.
  const again = replaceTextInXml(
    r.xml,
    "a:t",
    new Map([["Acme &amp; Co", "B&amp;B"]]),
  );
  assertEquals(again.applied, 1);
  assertStringIncludes(again.xml, ">B&amp;B</a:t>");
  assertEquals(
    replaceTextInXml(xml, "a:t", new Map([["missing", "x"]])).applied,
    0,
  );
});

Deno.test("enhance writes $, & and < round-trip into a valid docx part", async () => {
  await withTempDir(async (dir) => {
    const path = `${dir}/letter.docx`;
    await Deno.writeFile(
      path,
      docxBytes([[null, "Old fee"], [null, "AT&amp;T line"]]),
    );
    const api = stubOpenAi(JSON.stringify([
      { original: "Old fee", replacement: "Fee: $100/mo (was $&lt;90)" },
      { original: "AT&T line", replacement: "AT&T <unlimited> $1" },
    ]));
    const c = makeContext(dir);
    try {
      await methods.enhance.execute(
        methods.enhance.arguments.parse({ filePath: path, instructions: "x" }),
        c.ctx,
      );
    } finally {
      api.restore();
    }
    const xml = readGenerated(dir, ".docx").text("word/document.xml");
    assertEquals(entitiesWellFormed(xml), true);
    assertEquals(runTexts(xml, "w:t"), [
      "Fee: $100/mo (was $<90)",
      "AT&T <unlimited> $1",
    ]);
    assertEquals(c.writes[0].data.replacementsRequested, 2);
    assertEquals(c.writes[0].data.replacementsApplied, 2);
    assertEquals(
      c.infos.includes("enhance: applied 2 of 2 replacement(s)"),
      true,
    );
  });
});

Deno.test("compose escapes slide and speaker-note replacements in the pptx", async () => {
  await withTempDir(async (dir) => {
    const path = `${dir}/theme.pptx`;
    await Deno.writeFile(
      path,
      pptxBytes([["Old title"]], { 1: "Old notes" }),
    );
    const api = stubOpenAi(JSON.stringify([{
      slide: 1,
      replacements: [{ original: "Old title", replacement: "R&D: $5M <Q3>" }],
      speakerNotes: "Say $$ & smile",
    }]));
    const c = makeContext(dir);
    try {
      await methods.compose.execute(
        methods.compose.arguments.parse({ outline: "x", templatePath: path }),
        c.ctx,
      );
    } finally {
      api.restore();
    }
    const out = readGenerated(dir, ".pptx");
    const slide = out.text("ppt/slides/slide1.xml");
    const notes = out.text("ppt/notesSlides/notesSlide1.xml");
    assertEquals(entitiesWellFormed(slide) && entitiesWellFormed(notes), true);
    assertEquals(runTexts(slide, "a:t"), ["R&D: $5M <Q3>"]);
    assertEquals(notesText(notes), "Say $$ & smile");
    assertEquals(c.writes[0].data.replacementsApplied, 2);
  });
});

Deno.test("malformed or wrongly shaped model JSON fails with the method name and a quote", async () => {
  await withTempDir(async (dir) => {
    const docx = `${dir}/letter.docx`;
    await Deno.writeFile(docx, docxBytes([[null, "Old text"]]));
    const pptx = `${dir}/deck.pptx`;
    await Deno.writeFile(pptx, pptxBytes([["Title"]]));
    const cases: Array<
      [string, Record<string, unknown>, string, string]
    > = [
      [
        "enhance",
        { filePath: docx, instructions: "x" },
        "Sorry, I cannot help with that.",
        "enhance: the model did not return valid JSON",
      ],
      [
        "enhance",
        { filePath: pptx, instructions: "x" },
        '{"original":"Title","replacement":"T"}',
        "enhance: the model's JSON is not the expected shape",
      ],
      [
        "generate",
        { templatePath: docx, instructions: "x" },
        '[{"original":"Old text"}]',
        "generate: the model's JSON is not the expected shape",
      ],
      [
        "compose",
        { outline: "x", templatePath: pptx },
        '[{"slide":"one","replacements":"none"}]',
        "compose: the model's JSON is not the expected shape",
      ],
    ];
    for (const [method, args, reply, message] of cases) {
      const api = stubOpenAi(reply);
      const c = makeContext(dir);
      try {
        const e = await assertRejects(
          () =>
            methods[method].execute(
              methods[method].arguments.parse(args),
              c.ctx,
            ),
          Error,
          message,
        );
        assertStringIncludes(
          e.message,
          `First 200 characters of its reply: ${
            JSON.stringify(reply.slice(0, 200))
          }`,
        );
      } finally {
        api.restore();
      }
      assertEquals(c.writes.length, 0);
    }
    await assertRejects(() => Deno.stat(`${dir}/.swamp/generated-documents`));
  });
});

Deno.test("parseModelJson quotes at most 200 characters of a long bad reply", () => {
  const raw = "x".repeat(500);
  const e = assertThrows(() =>
    parseModelJson("generate", raw, z.array(z.string()))
  ) as Error;
  assertStringIncludes(e.message, JSON.stringify("x".repeat(200)));
  assertEquals(e.message.includes("x".repeat(201)), false);
  assertEquals(
    parseModelJson("generate", '```json\n["a"]\n```', z.array(z.string())),
    ["a"],
  );
});

Deno.test("replacements that match nothing fail the run; partial matches are flagged", async () => {
  await withTempDir(async (dir) => {
    const path = `${dir}/letter.docx`;
    await Deno.writeFile(path, docxBytes([[null, "Old text"]]));
    let api = stubOpenAi('[{"original":"Not in the doc","replacement":"x"}]');
    const c = makeContext(dir);
    try {
      await assertRejects(
        () =>
          methods.enhance.execute(
            methods.enhance.arguments.parse({
              filePath: path,
              instructions: "x",
            }),
            c.ctx,
          ),
        Error,
        "enhance: none of the 1 replacement(s) the model proposed matched",
      );
    } finally {
      api.restore();
    }
    assertEquals(c.writes.length, 0);
    await assertRejects(() => Deno.stat(`${dir}/.swamp/generated-documents`));

    const pptx = `${dir}/deck.pptx`;
    await Deno.writeFile(pptx, pptxBytes([["{{title}}"]]));
    api = stubOpenAi(JSON.stringify([
      { slide: 1, original: "{{title}}", replacement: "Acme" },
      { slide: 1, original: "{{missing}}", replacement: "x" },
    ]));
    try {
      await methods.generate.execute(
        methods.generate.arguments.parse({
          templatePath: pptx,
          instructions: "x",
        }),
        c.ctx,
      );
    } finally {
      api.restore();
    }
    assertEquals(c.writes[0].data.replacementsRequested, 2);
    assertEquals(c.writes[0].data.replacementsApplied, 1);
    assertEquals(
      c.infos.includes(
        "WARNING: generate: 1 of 2 replacement(s) matched no text and were skipped",
      ),
      true,
    );
  });
});

Deno.test("compose fails when no planned replacement matches the template", async () => {
  await withTempDir(async (dir) => {
    const path = `${dir}/theme.pptx`;
    await Deno.writeFile(path, pptxBytes([["Old title"]]));
    const api = stubOpenAi(JSON.stringify([{
      slide: 1,
      replacements: [{ original: "Invented", replacement: "New" }],
    }]));
    const c = makeContext(dir);
    try {
      await assertRejects(
        () =>
          methods.compose.execute(
            methods.compose.arguments.parse({
              outline: "x",
              templatePath: path,
            }),
            c.ctx,
          ),
        Error,
        "compose: none of the 1 replacement(s)",
      );
    } finally {
      api.restore();
    }
    assertEquals(c.writes.length, 0);
  });
});

Deno.test("enhance and generate reject anything but .docx/.pptx before any call", async () => {
  await withTempDir(async (dir) => {
    const api = stubOpenAi("[]");
    const c = makeContext(dir);
    try {
      for (
        const [method, args] of [
          ["enhance", { filePath: `${dir}/notes.pdf`, instructions: "x" }],
          ["enhance", { filePath: `${dir}/old.doc`, instructions: "x" }],
          ["generate", { templatePath: `${dir}/t.ppt`, instructions: "x" }],
          ["generate", { templatePath: `${dir}/t.txt`, instructions: "x" }],
        ] as const
      ) {
        await assertRejects(
          () =>
            methods[method].execute(
              methods[method].arguments.parse(args),
              c.ctx,
            ),
          Error,
          `${method}: unsupported file type`,
        );
      }
    } finally {
      api.restore();
    }
    assertEquals(api.calls.length, 0);
    assertEquals(c.writes.length, 0);
  });
});

Deno.test("the document schema declares every webpageDesign field, so CEL can read preflight", () => {
  // deno-lint-ignore no-explicit-any
  const schema = (model.resources.document.schema as any).strict();
  const data = {
    sourceFile: "https://example.com/",
    outputFile: "/tmp/x.html",
    fileType: "html",
    instructions: "brief",
    model: DEFAULT_DESIGN_MODEL,
    embeddedFonts: ["Placeholder Sans"],
    inlinedAssets: 2,
    preflight: {
      slideCount: 3,
      pdfPages: null,
      pageCountMatch: null,
      missingAssets: [],
    },
  };
  assertEquals(schema.parse(data).preflight.slideCount, 3);
  assertThrows(() => schema.parse({ ...data, undeclared: true }));
  assertThrows(() => schema.parse({ ...data, preflight: { slideCount: "3" } }));
});

Deno.test("Chromium keeps its sandbox unless running as root or opted out", () => {
  const saved = Deno.env.get("SWAMP_CHROMIUM_NO_SANDBOX");
  Deno.env.delete("SWAMP_CHROMIUM_NO_SANDBOX");
  try {
    let uid: number | null = 501;
    const s = stub(Deno, "uid", () => uid);
    try {
      assertEquals(chromiumSandboxFlags(), []);
      uid = null;
      assertEquals(chromiumSandboxFlags(), []);
      uid = 0;
      assertEquals(chromiumSandboxFlags(), ["--no-sandbox"]);
      uid = 501;
      for (const v of ["1", "true", "TRUE"]) {
        Deno.env.set("SWAMP_CHROMIUM_NO_SANDBOX", v);
        assertEquals(chromiumSandboxFlags(), ["--no-sandbox"]);
      }
      Deno.env.set("SWAMP_CHROMIUM_NO_SANDBOX", "0");
      assertEquals(chromiumSandboxFlags(), []);
    } finally {
      s.restore();
    }
    const denied = stub(Deno, "uid", () => {
      throw new Deno.errors.NotCapable("sys");
    });
    try {
      Deno.env.delete("SWAMP_CHROMIUM_NO_SANDBOX");
      assertEquals(chromiumSandboxFlags(), []);
    } finally {
      denied.restore();
    }
  } finally {
    if (saved === undefined) Deno.env.delete("SWAMP_CHROMIUM_NO_SANDBOX");
    else Deno.env.set("SWAMP_CHROMIUM_NO_SANDBOX", saved);
  }
});

Deno.test("reference screenshots launch Chromium without --no-sandbox by default", async () => {
  const saved = Deno.env.get("SWAMP_CHROMIUM_NO_SANDBOX");
  Deno.env.delete("SWAMP_CHROMIUM_NO_SANDBOX");
  const launches: string[][] = [];
  // stub() calls its fake without `new`, so this is a factory function that
  // returns the spawned-process object rather than a class.
  const fakeCommand = (_bin: string, o: { args?: string[] }) => ({
    spawn() {
      const args = o.args ?? [];
      launches.push(args);
      for (const a of args) {
        const png = a.match(/^--screenshot=(.+)$/);
        if (png) Deno.writeFileSync(png[1], new Uint8Array(2048));
      }
      return {
        status: Promise.resolve({ success: true, code: 0, signal: null }),
        kill() {},
      };
    },
  });
  // deno-lint-ignore no-explicit-any
  const cmd = stub(Deno, "Command", fakeCommand as any);
  const uid = stub(Deno, "uid", () => 501);
  try {
    await withTempDir(async (dir) => {
      for (const optIn of [undefined, "1"]) {
        if (optIn) Deno.env.set("SWAMP_CHROMIUM_NO_SANDBOX", optIn);
        const api = stubOpenAi("<html></html>");
        try {
          await methods.webpageDesign.execute(
            methods.webpageDesign.arguments.parse({
              brief: "x",
              references: ["https://example.com/"],
            }),
            makeContext(dir).ctx,
          );
        } finally {
          api.restore();
        }
      }
    });
  } finally {
    uid.restore();
    cmd.restore();
    if (saved === undefined) Deno.env.delete("SWAMP_CHROMIUM_NO_SANDBOX");
    else Deno.env.set("SWAMP_CHROMIUM_NO_SANDBOX", saved);
  }
  assertEquals(launches.length, 2);
  assertEquals(launches[0].includes("--no-sandbox"), false);
  assertEquals(launches[0].at(-1), "https://example.com/");
  assertEquals(launches[1].includes("--no-sandbox"), true);
});

Deno.test("compose writes notes to the part the slide's .rels names, across runs and fields", async () => {
  await withTempDir(async (dir) => {
    // Slide 1 links to notesSlide7.xml; slide 2 links to notesSlide3.xml.
    // The notes split one sentence across a plain and a bold run, carry a
    // second paragraph, and an in-body slide-number field.
    const rels = (target: string) =>
      strToU8(
        `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
          `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>` +
          `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="${target}"/>` +
          `</Relationships>`,
      );
    const multiRun = notesPart(
      `<a:p><a:pPr marL="0"/><a:r><a:rPr lang="en-US"/><a:t>Open with </a:t></a:r>` +
        `<a:r><a:rPr lang="en-US" b="1"/><a:t>the goal</a:t></a:r>` +
        `<a:fld id="{00000000-0000-0000-0000-000000000001}" type="slidenum"><a:t>1</a:t></a:fld>` +
        `<a:endParaRPr lang="en-US"/></a:p>` +
        `<a:p><a:r><a:rPr lang="en-US"/><a:t>Then pause.</a:t></a:r></a:p>`,
      1,
    );
    const second = notesPart(
      `<a:p><a:r><a:rPr lang="en-US"/><a:t>Second slide notes</a:t></a:r></a:p>`,
      2,
    );
    const bytes = zipSync({
      "[Content_Types].xml": strToU8("<Types/>"),
      "ppt/slides/slide1.xml": strToU8(
        "<p:sld><a:p><a:r><a:t>Old title</a:t></a:r></a:p></p:sld>",
      ),
      "ppt/slides/slide2.xml": strToU8(
        "<p:sld><a:p><a:r><a:t>Second</a:t></a:r></a:p></p:sld>",
      ),
      "ppt/slides/_rels/slide1.xml.rels": rels(
        "../notesSlides/notesSlide7.xml",
      ),
      "ppt/slides/_rels/slide2.xml.rels": rels(
        "../notesSlides/notesSlide3.xml",
      ),
      "ppt/notesSlides/notesSlide7.xml": strToU8(multiRun),
      "ppt/notesSlides/notesSlide3.xml": strToU8(second),
      // A decoy at slide 1's position that must not be read or written.
      "ppt/notesSlides/notesSlide1.xml": strToU8(
        notesPart(`<a:p><a:r><a:t>Decoy</a:t></a:r></a:p>`, 9),
      ),
    });
    const path = `${dir}/theme.pptx`;
    await Deno.writeFile(path, bytes);

    // analyze reads notes through the .rels, joins runs, drops field text.
    const a = makeContext(dir);
    await methods.analyze.execute(
      methods.analyze.arguments.parse({ filePath: path }),
      a.ctx,
    );
    const analyzed = JSON.parse(a.writes[0].data.content);
    assertEquals(
      analyzed.slides[0].speakerNotes,
      "Open with the goal\nThen pause.",
    );
    assertEquals(analyzed.slides[1].speakerNotes, "Second slide notes");

    const api = stubOpenAi(JSON.stringify([{
      slide: 1,
      replacements: [{ original: "Old title", replacement: "Acme Plan" }],
      speakerNotes: "Lead with R&D.\nClose on $5M <net>.\nTake questions.",
    }, {
      slide: 2,
      replacements: [],
      speakerNotes: "Wrap up.",
    }]));
    const c = makeContext(dir);
    try {
      await methods.compose.execute(
        methods.compose.arguments.parse({ outline: "x", templatePath: path }),
        c.ctx,
      );
    } finally {
      api.restore();
    }
    const out = readGenerated(dir, ".pptx");
    const n7 = out.text("ppt/notesSlides/notesSlide7.xml");
    assertEquals(entitiesWellFormed(n7), true);
    assertEquals(
      notesText(n7),
      "Lead with R&D.\nClose on $5M <net>.\nTake questions.",
    );
    // Paragraph and first-run formatting survive; the extra bold run and the
    // in-body field of the rewritten paragraph are gone; the slide-number
    // placeholder and slide-image placeholder are untouched.
    assertStringIncludes(
      n7,
      '<a:p><a:pPr marL="0"/><a:r><a:rPr lang="en-US"/><a:t>Lead with R&amp;D.</a:t></a:r><a:endParaRPr lang="en-US"/></a:p>',
    );
    assertEquals(n7.includes('b="1"'), false);
    assertEquals(n7.includes("Open with"), false);
    assertStringIncludes(n7, 'type="slidenum"><a:t>1</a:t></a:fld>');
    assertStringIncludes(n7, '<p:ph type="sldImg"/>');
    assertEquals(
      notesText(out.text("ppt/notesSlides/notesSlide3.xml")),
      "Wrap up.",
    );
    assertEquals(
      out.text("ppt/notesSlides/notesSlide1.xml"),
      notesPart(`<a:p><a:r><a:t>Decoy</a:t></a:r></a:p>`, 9),
    );
    assertEquals(c.writes[0].data.replacementsRequested, 3);
    assertEquals(c.writes[0].data.replacementsApplied, 3);
  });
});

Deno.test("notes helpers ignore field text and refuse a part with no body placeholder", () => {
  const noBody =
    `<p:notes><p:cSld><p:spTree><p:sp><p:nvSpPr><p:nvPr><p:ph type="sldNum"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:fld type="slidenum"><a:t>4</a:t></a:fld></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>`;
  assertEquals(notesText(noBody), "");
  assertEquals(replaceNotesBody(noBody, "x"), undefined);
  const one = notesPart(
    `<a:p><a:r><a:t>A</a:t></a:r><a:br/><a:r><a:t>B</a:t></a:r></a:p><a:p><a:r><a:t>C</a:t></a:r></a:p>`,
    1,
  );
  assertEquals(notesText(one), "A\nB\nC");
  // Fewer lines than paragraphs: surplus paragraphs are removed.
  const shrunk = replaceNotesBody(one, "Only")!;
  assertEquals(notesText(shrunk), "Only");
  assertEquals(shrunk.includes(">C<"), false);
});
