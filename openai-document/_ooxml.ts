import { strFromU8, strToU8, unzipSync, zipSync } from "npm:fflate@0.8.4";

/** Read accessor for a single archive entry — the subset of JSZip's file object used here. */
interface OoxmlEntry {
  async(type: "string"): Promise<string>;
}

/**
 * Minimal Office Open XML (.docx/.pptx) zip container backed by `fflate`.
 *
 * Replaces the small slice of the JSZip API this model relied on:
 * `loadAsync` → {@link OoxmlZip.load}, `zip.files` (entry-path map for
 * enumeration), `zip.file(path).async("string")` (read an entry as UTF-8
 * text), `zip.file(path, content)` (replace/add an entry), and
 * `zip.generateAsync({ type: "uint8array" })` (re-emit the archive).
 *
 * OOXML packages are ordinary zip archives with no stored-first-entry
 * requirement (unlike ODF/epub), so a straight unzip → modify → rezip
 * round-trip preserves every part the package needs — `[Content_Types].xml`,
 * the relationship files, and media — which is exactly what enhance/generate/
 * compose depend on when they rewrite a single XML part in place.
 */
export class OoxmlZip {
  /** Entry-path map; values are unused and only mirror JSZip's `.files` for `Object.keys`. */
  readonly files: Record<string, true> = {};
  #entries: Record<string, Uint8Array>;

  private constructor(entries: Record<string, Uint8Array>) {
    this.#entries = entries;
    for (const path of Object.keys(entries)) this.files[path] = true;
  }

  /** Parse a .docx/.pptx byte buffer into an editable container. */
  static load(data: Uint8Array): Promise<OoxmlZip> {
    return Promise.resolve(new OoxmlZip(unzipSync(data)));
  }

  /** Read an entry as UTF-8 text (returns null if the entry is absent). */
  file(path: string): OoxmlEntry | null;
  /** Replace (or add) an entry from UTF-8 text. */
  file(path: string, content: string): void;
  file(path: string, content?: string): OoxmlEntry | null | void {
    if (content !== undefined) {
      this.#entries[path] = strToU8(content);
      this.files[path] = true;
      return;
    }
    const bytes = this.#entries[path];
    if (!bytes) return null;
    return { async: (_type: "string") => Promise.resolve(strFromU8(bytes)) };
  }

  /** Re-emit the archive as bytes (deflate-compressed, the standard for OOXML). */
  generateAsync(_opts: { type: "uint8array" }): Promise<Uint8Array> {
    return Promise.resolve(zipSync(this.#entries));
  }
}
