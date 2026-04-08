/**
 * Zero-width steganography / forensic fingerprinting.
 *
 * Encodes a payload string into an invisible zero-width character sequence and
 * embeds it into document content using host-specific Office.js APIs.
 *
 * Encoding scheme:
 *   - Each character of the payload → 8-bit binary
 *   - '0' → Zero-Width Space       (U+200B)
 *   - '1' → Zero-Width Non-Joiner  (U+200C)
 */

const ZWS = "\u200B"; // Zero-Width Space      (bit 0)
const ZWNJ = "\u200C"; // Zero-Width Non-Joiner (bit 1)

/** Encode a plaintext string into a zero-width character sequence. */
export function encodeZeroWidth(payload: string): string {
  let result = "";
  for (let i = 0; i < payload.length; i++) {
    const byte = payload.charCodeAt(i);
    for (let bit = 7; bit >= 0; bit--) {
      result += (byte >> bit) & 1 ? ZWNJ : ZWS;
    }
  }
  return result;
}

/** Decode a zero-width character sequence back to plaintext (for testing). */
export function decodeZeroWidth(encoded: string): string {
  // Strip anything that isn't a ZWS/ZWNJ.
  const bits = encoded.replace(new RegExp(`[^${ZWS}${ZWNJ}]`, "g"), "");
  let result = "";
  for (let i = 0; i + 8 <= bits.length; i += 8) {
    let byte = 0;
    for (let bit = 0; bit < 8; bit++) {
      if (bits[i + bit] === ZWNJ) {
        byte |= 1 << (7 - bit);
      }
    }
    result += String.fromCharCode(byte);
  }
  return result;
}

// ---------------------------------------------------------------------------
// Host-specific fingerprint embedding
// ---------------------------------------------------------------------------

/**
 * Route to the correct host-specific embedding strategy based on
 * `Office.context.host`.
 */
export async function embedFingerprint(payload: string): Promise<string> {
  const encoded = encodeZeroWidth(payload);
  const host = Office.context.host;

  switch (host) {
    case Office.HostType.Word:
      return embedInWord(encoded);
    case Office.HostType.Excel:
      return embedInExcel(encoded);
    case Office.HostType.PowerPoint:
      return embedInPowerPoint(encoded);
    default:
      throw new Error(`Unsupported Office host: ${host}`);
  }
}

// ---------------------------------------------------------------------------
// Word: insert after sentence-ending periods
// ---------------------------------------------------------------------------

async function embedInWord(encoded: string): Promise<string> {
  return Word.run(async (context) => {
    const body = context.document.body;
    // Search for periods that terminate sentences (period followed by a space
    // or end-of-paragraph). The wildcard pattern ". " catches most cases.
    const searchResults = body.search(".", {
      matchWildcards: false,
    });
    searchResults.load("items");
    await context.sync();

    let insertions = 0;
    for (const range of searchResults.items) {
      // Insert the zero-width fingerprint immediately after each period.
      range.insertText(encoded, Word.InsertLocation.after);
      insertions++;
    }
    await context.sync();

    return `Word: fingerprint inserted after ${insertions} period(s).`;
  });
}

// ---------------------------------------------------------------------------
// Excel: append to text cells in the used range
// ---------------------------------------------------------------------------

async function embedInExcel(encoded: string): Promise<string> {
  return Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const usedRange = sheet.getUsedRangeOrNullObject(true /* valuesOnly */);
    usedRange.load(["values", "rowCount", "columnCount"]);
    await context.sync();

    if (usedRange.isNullObject) {
      return "Excel: no used range found — nothing to fingerprint.";
    }

    const values: (string | number | boolean)[][] = usedRange.values;
    let cellsTagged = 0;

    for (let r = 0; r < usedRange.rowCount; r++) {
      for (let c = 0; c < usedRange.columnCount; c++) {
        const val = values[r][c];
        if (typeof val === "string" && val.length > 0) {
          values[r][c] = val + encoded;
          cellsTagged++;
        }
      }
    }

    if (cellsTagged > 0) {
      usedRange.values = values;
      await context.sync();
    }

    return `Excel: fingerprint appended to ${cellsTagged} text cell(s).`;
  });
}

// ---------------------------------------------------------------------------
// PowerPoint: apply to the currently selected shape / text
// ---------------------------------------------------------------------------

async function embedInPowerPoint(encoded: string): Promise<string> {
  return PowerPoint.run(async (context) => {
    // PowerPoint's JS API is more limited — we work with the active slide's
    // shapes.  Try the selected shape first, fall back to all shapes on the
    // active slide.
    const presentation = context.presentation;
    const slides = presentation.slides;
    slides.load("items");
    await context.sync();

    if (slides.items.length === 0) {
      return "PowerPoint: presentation has no slides.";
    }

    // Use getSelectedSlides if available, otherwise default to the first slide.
    let targetSlide: PowerPoint.Slide;
    try {
      const selectedSlides = presentation.getSelectedSlides();
      selectedSlides.load("items");
      await context.sync();
      targetSlide =
        selectedSlides.items.length > 0
          ? selectedSlides.items[0]
          : slides.items[0];
    } catch {
      // getSelectedSlides may not be available in all environments.
      targetSlide = slides.items[0];
    }

    const shapes = targetSlide.shapes;
    shapes.load("items");
    await context.sync();

    let shapesTagged = 0;

    for (const shape of shapes.items) {
      try {
        const textFrame = shape.textFrame;
        textFrame.load("hasText");
        await context.sync();

        if (textFrame.hasText) {
          const textRange = textFrame.textRange;
          textRange.load("text");
          await context.sync();

          // Append the zero-width fingerprint to the existing text.
          textRange.text = textRange.text + encoded;
          shapesTagged++;
        }
      } catch {
        // Shape may not have a text frame (e.g., images). Skip silently.
        continue;
      }
    }
    await context.sync();

    if (shapesTagged === 0) {
      return "PowerPoint: no text shapes found on the current slide.";
    }
    return `PowerPoint: fingerprint applied to ${shapesTagged} shape(s).`;
  });
}
