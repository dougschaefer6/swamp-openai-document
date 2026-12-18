# OpenAI Document Extension for Swamp

A swamp extension that reads, modifies, and generates Microsoft Office documents (`.pptx` and `.docx`), composes full decks from outlines using your own theme template, and produces pixel-perfect PDFs and self-contained HTML/CSS pages from natural language and visual references, all through the OpenAI API. Text content can be analyzed, rewritten, or generated from scratch while keeping the original formatting and design intact, and the rendering methods produce print-quality output via headless Chromium.

This is built for the case where you have a working template (a proposal, a deck, a report) and you want AI to fill it in, polish it, or restructure its content without producing the unstyled, default-formatted output you get from typical AI document tools. The extension parses OOXML directly, so it works with any compliant `.pptx` or `.docx` file regardless of the editor that produced it. The `compose` method takes any branded `.pptx` template and turns an outline into a fully-populated deck (your-theme version of what Gamma does), and `webpageDesign` produces self-contained HTML/CSS pages that mimic the visual language of one or more reference design images via GPT vision.

## Prerequisites

The extension needs three things in place before any method will run, and the third applies only to the methods that render pages through a browser:

- An OpenAI API account ([platform.openai.com](https://platform.openai.com)) with access to current chat-completions models (the defaults are `gpt-6-luna` and `gpt-6.1-terra`)
- Swamp installed and a repository initialized
- For `design`, `reviewDeck`, and the `webpageDesign` previews, a headless browser: `chromium-browser` on `PATH`, a Windows Chrome or Edge when running under WSL, or any Chromium-family binary named by `SWAMP_CHROMIUM_BIN` (for example Google Chrome on macOS).

`analyze`, `enhance`, `generate`, `compose`, and `listModels` operate purely on OOXML or the API and don't require a browser.

The headless browser runs with Chromium's sandbox on, because `webpageDesign` screenshots arbitrary third-party reference pages. `--no-sandbox` is added only when swamp runs as root (uid 0), where Chromium refuses to start sandboxed, or when you set `SWAMP_CHROMIUM_NO_SANDBOX=1` for a host where the sandbox cannot start, such as some containers. Prefer running as a non-root user over setting the variable.

## Installation

The extension installs from the swamp registry with a single pull:

```bash
swamp extension pull @dougschaefer/openai-document
```

## Setup

Create a vault and store your API key:

```bash
swamp vault create local_encryption openai
swamp vault put openai api-key
```

Create a model instance wired to the vault:

```bash
swamp model create @dougschaefer/openai-document docs \
  --global-arg 'apiKey=${{ vault.get("openai", "api-key") }}'
```

## Methods

The extension exposes eight methods, and they fall into three groups: `analyze`, `enhance`, `generate` and `compose` work on OOXML documents, `design`, `webpageDesign` and `reviewDeck` work on HTML and the headless browser, and `listModels` checks what the API key can reach.

| Method | Description |
|--------|-------------|
| `analyze` | Parse a `.pptx` or `.docx` and return its structure (slides, sections, paragraphs, speaker notes) as a JSON-stringified content tree |
| `enhance` | Rewrite the text of an existing `.pptx` or `.docx` per natural-language instructions, preserving every aspect of the formatting, layout, and design |
| `generate` | Populate a `.pptx` or `.docx` template with new content. Treats the source file as a structural template and replaces its text with GPT-generated content per your instructions |
| `compose` | Expand an outline into a fully-populated `.pptx` using your supplied template as the visual theme. Each template slide becomes one card; GPT structured output drives titles, body content, and speaker notes per slide |
| `design` | Design a new PDF from scratch. GPT writes a complete HTML+CSS document based on your design and content instructions, and headless Chromium renders it to a pixel-perfect PDF. Optionally pulls source content from an existing `.docx` |
| `listModels` | List the OpenAI models the API key can use, with each one's announced `shutdown_date`. Read-only and spends no tokens |
| `reviewDeck` | Review a built HTML slide deck before export: deterministic layout checks, repetition checks, a numbered contact sheet, and an optional GPT vision design critique, ending in a pass/fail verdict |
| `webpageDesign` | Generate a self-contained responsive HTML/CSS webpage that mimics the visual language of one or more reference design images. GPT vision analyzes the references for layout, typography, and color, then produces an HTML file populated with your supplied content. Optionally renders PNG/PDF previews |

## Usage

The examples below run against the `docs` model instance created under Setup, and each one shows the minimum input a method needs along with the optional inputs most worth knowing.

### Analyze a Document

`analyze` reads a document without making a billed OpenAI call, which makes it the cheap first step when a workflow needs to know what a file contains before deciding what to do with it.

```bash
swamp model method run docs analyze --input '{
  "filePath": "/absolute/path/to/proposal.docx"
}'
```

Returns the document's heading structure, paragraph count, and full text content. The output artifact has a `content` field (JSON-stringified) that downstream models or workflows can read with CEL expressions to drive further automation.

### Enhance an Existing Document

`enhance` takes an existing document and a set of plain-language instructions, and rewrites the text in place:

```bash
swamp model method run docs enhance --input '{
  "filePath": "/absolute/path/to/draft.docx",
  "instructions": "Tighten the executive summary, remove passive voice throughout, and replace any reference to dates with the actual date format MMMM D, YYYY."
}'
```

The original file's formatting, fonts, colors, images, and layout are preserved. Only the text content inside the OOXML text elements is replaced with the enhanced versions.

How replacements are applied, for `enhance`, `generate`, and `compose` alike:

- Only `.docx` and `.pptx` are accepted (`compose` takes a `.pptx` template). Any other extension fails before the model is called.
- The model's reply must be a JSON array of the documented shape. A reply that is not JSON, or not that shape, fails with an error that names the method and quotes the first 200 characters of the reply.
- Replacement text is XML-escaped before it is written, so `&`, `<`, `>`, quotes, and `$` land in the document literally.
- Each replacement must match the whole text of a run exactly. The method logs how many matched and stores `replacementsRequested` and `replacementsApplied` on the `document` resource. When the model proposed replacements and none matched, the method fails and writes no file; a partial match logs a `WARNING:` line naming how many were skipped.

### Generate from a Template

`generate` treats the source file as a structure to fill rather than text to polish, so the instructions and context describe the content you want rather than the edits you want made:

```bash
swamp model method run docs generate --input '{
  "templatePath": "/absolute/path/to/template.pptx",
  "instructions": "Sales deck for Acme Corp introducing its new project-tracking service",
  "context": "Acme has 6 offices and about 500 employees."
}'
```

The slide layouts, master slides, theme colors, and image placements stay; the text in each slide is replaced with content GPT generates from your instructions and context.

### Design a PDF From Instructions

`design` starts from nothing but a description, as GPT writes the full HTML and CSS and headless Chromium renders the PDF:

```bash
swamp model method run docs design --input '{
  "instructions": "Modern proposal for Acme Corp, blue and white color scheme, clean two-column layout with geometric accents. Cover page with full-bleed color block and logo placement, then sections for executive summary, scope, timeline, and pricing.",
  "context": "Acme Corp is a 2,000-employee SaaS company evaluating a new collaboration platform for its 3 offices.",
  "model": "gpt-6.1-terra"
}'
```

Use `contentSource` to seed the design with content extracted from an existing `.docx`:

```bash
swamp model method run docs design --input '{
  "contentSource": "/absolute/path/to/old-proposal.docx",
  "instructions": "Restructure this proposal into a modern two-column design with our brand colors (#1E40AF, #FFFFFF, #F59E0B). Keep all the content but reflow it for visual clarity.",
  "model": "gpt-6.1-terra"
}'
```

### Compose a Deck From an Outline

Use a branded `.pptx` template as the theme, and every slide in the template becomes one card in the output. Compose generates a per-slide title, body, and speaker notes from your outline and replaces the template's existing text in place. Speaker notes go into the body placeholder of the notes slide that each slide links to in its `.rels` part, one paragraph per line, keeping the template's paragraph and run formatting; slides without a notes slide in the template get none.

```bash
swamp model method run docs compose --input '{
  "outline": "Pitch for Acme on a managed support service:\n- Service overview and 24/7 coverage\n- Onboarding plan: discovery, baseline, rollout\n- Tiered service model and SLAs\n- Reporting cadence and QBR rhythm\n- Pricing summary and next steps",
  "templatePath": "/absolute/path/to/deck-template.pptx",
  "tone": "executive briefing, confident",
  "audience": "Acme CIO and IT directors",
  "outputName": "acme-support-deck"
}'
```

Pre-trim or duplicate slides in the template to control how many cards you want, since the method walks one slide per template slide.

### Design a Webpage From References

Pass one or more reference designs (local image files or URLs) and a brief describing what the page is for. GPT vision studies the references for layout, typography, and color, then writes a self-contained HTML/CSS page using your content.

```bash
swamp model method run docs webpageDesign --input '{
  "brief": "Landing page for Acme Corp. Hero with headline \"Work Smarter With Acme\", three-up service tiers, dashboard screenshot section, customer logos, CTA to schedule a discovery call.",
  "references": [
    "/path/to/inspiration/linear-landing.png",
    "/path/to/inspiration/vercel-pricing.png"
  ],
  "styleNotes": "Brand colors #0A2540 navy and #FFB000 amber. Use Inter font.",
  "responsive": true,
  "renderPreview": true
}'
```

`renderPreview: true` produces a PNG screenshot at 1440px wide and a PDF alongside the HTML, all written under `.swamp/generated-documents/`.

### Paginated decks and local assets

For slide decks and other paginated output, four inputs move the failure-prone work out of the model and into deterministic post-processing:

- `fontFiles`: local `.woff2`/`.woff`/`.ttf`/`.otf` files embedded as `@font-face` data URIs after generation. The model is only told the family names exist; it is forbidden from writing `@font-face`, `@import`, or base64 itself (a token-capped completion cannot carry font bytes and will hallucinate them).
- `inlineLocalAssets`: after generation, every local absolute-path image reference (`img src` and CSS `url()`) is inlined as a data URI, so the HTML artifact is fully self-contained and portable.
- `deckContract`: appends hard sizing/fragmentation rules to the prompt (fixed-size `section.slide` pages, no viewport clamps, decor conventions), injects print-safety guard CSS after generation (Chromium's print pipeline scales the whole document when anything exceeds the page width, which silently drops images that straddle page breaks), validates that referenced local assets exist, and checks the rendered PDF's page count against the slide count. The result lands in the data record as a `preflight` block: `{ slideCount, pdfPages, pageCountMatch, missingAssets }`, declared in the `document` schema so a workflow can gate on it, for example `${{ data.latest("docs", "<outputName>").attributes.preflight.pageCountMatch == true }}`. `pdfPages` and `pageCountMatch` are `null` when no PDF was rendered. `embeddedFonts` and `inlinedAssets` are recorded alongside it.
- `pageWidth` / `pageHeight`: deck page size in px, default 1280x720 (16:9).

The `@dougschaefer/branded-deck` extension ships a `compose-branded-deck` workflow that drives this method with `deckContract` and `inlineLocalAssets` on by default.

### Review a Built Deck

`reviewDeck` checks a finished HTML deck before it is exported, and the `failOn` and `waive` inputs decide what counts as a failure:

```bash
swamp model method run docs reviewDeck --input '{
  "htmlPath": "/absolute/path/to/deck.html",
  "failOn": "warning",
  "waive": ["7:layout-repeat"]
}'
```

`reviewDeck` loads the deck in headless Chromium and measures every slide (one `slideSelector` element per page). The deterministic checks flag a headline that sits off the deck's usual position or wraps, content that crowds the footer or runs past the content margins, clipped overflow, card rows whose headings do not line up, and em dashes in visible text. The repetition checks flag the same visual layout on adjacent slides or on more than `maxLayoutUses` slides, and the same `phraseWords`-word phrase on two or more slides. I also render a numbered contact sheet of the whole deck and larger six-slide review sheets into `reviewDir` (a `review` folder beside the deck by default).

With `critique` on (the default), the review sheets go to GPT vision for a design critique of balance, spacing, and alignment. Pass `houseRules` to describe the deliberate conventions of your template so the critique does not report them. Every finding has a severity, and `failOn` sets the lowest severity that fails the review; `waive` accepts a check name (`repeated-phrase`) or a `slide:check` pair (`7:layout-repeat`). The `deckReview` resource records the findings, the sheet paths, a Markdown summary path, and the `passed` flag a workflow can gate export on. I report at most 25 repeated phrases and set `phrasesTruncated` when there were more. If the critique of a review sheet fails, I record a `design-critique-failed` warning rather than letting an unreviewed sheet pass silently. With `critique` off the method makes no OpenAI call at all.

### List Available Models

`listModels` is the read-only way to see which model IDs your key can use, optionally narrowed by a substring filter:

```bash
swamp model method run docs listModels --input '{"filter": "gpt-6"}'
```

This calls `GET /v1/models` and stores each model's ID, owner, and `shutdown_date` in a `models` resource, so you can check an ID before passing it as `model` to another method.

## Model Selection

Every method that calls OpenAI accepts a `model` parameter, which takes any chat-completions model ID your key can use. Defaults vary per method:

- `enhance` and `generate` default to `gpt-6-luna`, OpenAI's named replacement for the GPT-4o and GPT-4.1 family and the cheapest current model, which is enough for text rewriting.
- `design`, `compose`, `webpageDesign`, and `reviewDeck` default to `gpt-6.1-terra`, which handles HTML/CSS layout and visual reasoning better.

Other current IDs include `gpt-6.2-sol` (balanced) and `gpt-6.3-astra` (flagship). Run `listModels` for the full list your key can see.

Before it spends any tokens, each method looks its model up with `GET /v1/models/{id}`. An unknown ID fails right away, as does a model whose `shutdown_date` has passed. A model with an announced shutdown date still in the future runs, but the method logs a `WARNING:` line naming that date. Warnings are logged at info level with a `WARNING:` prefix, because swamp hides warn-level lines at its default verbosity. OpenAI removes `gpt-4o`, `gpt-4o-mini`, `gpt-4.1`, and `gpt-4.1-mini` from the API on 2027-01-14. They still work until then if you pass them explicitly.

Newer models count hidden reasoning tokens against the completion cap. For those I send `max_completion_tokens` with extra headroom and leave `temperature` unset, since they reject non-default values. Legacy `gpt-4*` models still get the temperature each method has always used.

## Outputs

Generated files are written to `<repo>/.swamp/generated-documents/` as standard `.pptx`, `.docx`, `.pdf`, `.html`, or `.png` files named `<outputName>-<timestamp>.<ext>`; the source file is never modified. `reviewDeck` is the exception: its contact sheet, review sheets, and summary go to a `review/` folder beside the deck, or to `reviewDir` when you pass one. Set `SWAMP_OUTPUT_COPY_DIR` to also copy `design`, `compose`, and `webpageDesign` output to a directory of your choice. Resource artifacts are tracked with version history and the file paths are recorded as data attributes that downstream models can reference via CEL.

## Cost

OpenAI charges per token, and the cost depends on the model you choose. `design`, `compose`, and `webpageDesign` use the most tokens because they write complete HTML or a full deck. `enhance` and `generate` use far fewer, `reviewDeck` sends one image per six slides when `critique` is on, and `analyze` and `listModels` make no billed call. Current pricing is at [openai.com/api/pricing](https://openai.com/api/pricing).

## Quality and Testing

I have tested this extension against the OpenAI API in a production integration lab. In 2026.12.14.1 I verified `listModels`, `analyze` (on a real `.pptx` and `.docx` after the fflate 0.8.4 update), and `reviewDeck` with a `gpt-6.1-terra` critique against the live API. The new default models for `design`, `enhance`, `generate`, `compose`, and `webpageDesign` go through the same request path, and mocked unit tests cover it, but I have not re-run those methods live. Unit tests cover every method with OpenAI and the headless browser faked: the OOXML rewrites in `analyze`, `enhance`, `generate` and `compose`, the HTML and PDF pipeline in `design` and `webpageDesign`, and `reviewDeck` end to end, including its in-page measurement script run against a stub DOM. Further tests cover XML escaping of `&`, `<`, `>` and `$` through a real zip part, rejection of malformed or wrongly shaped model JSON, zero-match failure, file-type checks, every resource write against its declared schema, and when the Chromium sandbox is turned off. I am solely responsible for this integration. OpenAI does not provide direct support for third-party swamp extensions.

## License

MIT. See [LICENSE](LICENSE.txt) for details.
