/**
 * Classification levels and Custom XML Part management for DLP tagging.
 *
 * Uses Office.context.document.customXmlParts to store classification metadata
 * in a format consumable by a Rust-based DLP scanner:
 *   <DLP><Classification>...</Classification></DLP>
 */

// Ordered from least to most sensitive — index is the severity rank.
export const CLASSIFICATION_LEVELS = [
  "Public",
  "Internal",
  "Confidential",
  "Strictly Confidential",
] as const;

export type ClassificationLevel = (typeof CLASSIFICATION_LEVELS)[number];

/** The XML namespace used to identify our DLP Custom XML Part. */
const DLP_NAMESPACE = "urn:dlp:classification";

/** Build the XML string stored inside the Custom XML Part. */
export function buildDlpXml(
  classification: ClassificationLevel,
  downgradeToken?: string
): string {
  const tokenNode = downgradeToken
    ? `<DowngradeToken>${downgradeToken}</DowngradeToken>`
    : "";
  return `<DLP xmlns="${DLP_NAMESPACE}"><Classification>${classification}</Classification>${tokenNode}</DLP>`;
}

/** Return the numeric rank of a classification (higher = more sensitive). */
export function classificationRank(level: ClassificationLevel): number {
  return CLASSIFICATION_LEVELS.indexOf(level);
}

/** Determine whether moving from `from` to `to` constitutes a downgrade. */
export function isDowngrade(
  from: ClassificationLevel,
  to: ClassificationLevel
): boolean {
  return classificationRank(to) < classificationRank(from);
}

// ---------------------------------------------------------------------------
// Custom XML Part helpers
// ---------------------------------------------------------------------------

interface DlpXmlResult {
  classification: ClassificationLevel | null;
  xmlPartId: string | null;
}

/**
 * Read the existing DLP Custom XML Part from the document.
 * Returns the current classification and the part ID (for deletion on update).
 */
export function readExistingClassification(): Promise<DlpXmlResult> {
  return new Promise((resolve, reject) => {
    Office.context.document.customXmlParts.getByNamespaceAsync(
      DLP_NAMESPACE,
      (result: Office.AsyncResult<Office.CustomXmlPart[]>) => {
        if (result.status === Office.AsyncResultStatus.Failed) {
          reject(new Error(result.error.message));
          return;
        }

        const parts = result.value;
        if (!parts || parts.length === 0) {
          resolve({ classification: null, xmlPartId: null });
          return;
        }

        // Use the first matching part.
        const part = parts[0];
        part.getXmlAsync((xmlResult: Office.AsyncResult<string>) => {
          if (xmlResult.status === Office.AsyncResultStatus.Failed) {
            reject(new Error(xmlResult.error.message));
            return;
          }

          const xml = xmlResult.value;
          const match = xml.match(
            /<Classification>(.*?)<\/Classification>/
          );
          const classification = match
            ? (match[1] as ClassificationLevel)
            : null;
          resolve({ classification, xmlPartId: part.id });
        });
      }
    );
  });
}

/**
 * Delete an existing Custom XML Part by ID.
 */
export function deleteXmlPart(partId: string): Promise<void> {
  return new Promise((resolve, reject) => {
    Office.context.document.customXmlParts.getByIdAsync(
      partId,
      (result: Office.AsyncResult<Office.CustomXmlPart>) => {
        if (result.status === Office.AsyncResultStatus.Failed) {
          reject(new Error(result.error.message));
          return;
        }
        result.value.deleteAsync(
          (delResult: Office.AsyncResult<void>) => {
            if (delResult.status === Office.AsyncResultStatus.Failed) {
              reject(new Error(delResult.error.message));
              return;
            }
            resolve();
          }
        );
      }
    );
  });
}

/**
 * Add a new DLP Custom XML Part to the document.
 */
export function addXmlPart(xml: string): Promise<string> {
  return new Promise((resolve, reject) => {
    Office.context.document.customXmlParts.addAsync(
      xml,
      (result: Office.AsyncResult<Office.CustomXmlPart>) => {
        if (result.status === Office.AsyncResultStatus.Failed) {
          reject(new Error(result.error.message));
          return;
        }
        resolve(result.value.id);
      }
    );
  });
}
