/**
 * Task pane entry point — initializes the Office Add-in, binds UI events, and
 * orchestrates classification, downgrade detection, and steganographic
 * fingerprinting.
 */

import "./taskpane.css";
import {
  ClassificationLevel,
  CLASSIFICATION_LEVELS,
  buildDlpXml,
  isDowngrade,
  readExistingClassification,
  deleteXmlPart,
  addXmlPart,
} from "./classification";
import { generateDowngradeToken } from "./downgrade";
import { embedFingerprint } from "./steganography";

// ---------------------------------------------------------------------------
// DOM references
// ---------------------------------------------------------------------------

let selectEl: HTMLSelectElement;
let applyBtn: HTMLButtonElement;
let currentBadge: HTMLDivElement;
let hostInfo: HTMLDivElement;
let downgradeSection: HTMLElement;
let downgradeDetails: HTMLDivElement;
let fingerprintSection: HTMLElement;
let fingerprintDetails: HTMLParagraphElement;
let errorSection: HTMLElement;
let errorMessage: HTMLDivElement;

// ---------------------------------------------------------------------------
// Initialization
// ---------------------------------------------------------------------------

Office.onReady((info) => {
  // Grab DOM elements.
  selectEl = document.getElementById(
    "classification-select"
  ) as HTMLSelectElement;
  applyBtn = document.getElementById("apply-btn") as HTMLButtonElement;
  currentBadge = document.getElementById(
    "current-classification"
  ) as HTMLDivElement;
  hostInfo = document.getElementById("host-info") as HTMLDivElement;
  downgradeSection = document.getElementById(
    "downgrade-warning"
  ) as HTMLElement;
  downgradeDetails = document.getElementById(
    "downgrade-details"
  ) as HTMLDivElement;
  fingerprintSection = document.getElementById(
    "fingerprint-status"
  ) as HTMLElement;
  fingerprintDetails = document.getElementById(
    "fingerprint-details"
  ) as HTMLParagraphElement;
  errorSection = document.getElementById("error-section") as HTMLElement;
  errorMessage = document.getElementById("error-message") as HTMLDivElement;

  // Show which host is running.
  const hostNames: Record<string, string> = {
    [Office.HostType.Word]: "Word",
    [Office.HostType.Excel]: "Excel",
    [Office.HostType.PowerPoint]: "PowerPoint",
  };
  const hostName = hostNames[info.host!] ?? String(info.host);
  hostInfo.textContent = `Running in ${hostName} (${info.platform})`;

  // Enable the Apply button when a classification is selected.
  selectEl.addEventListener("change", () => {
    applyBtn.disabled = !selectEl.value;
  });

  // Bind the Apply button.
  applyBtn.addEventListener("click", onApplyClassification);

  // Load the current classification on startup.
  loadCurrentClassification();
});

// ---------------------------------------------------------------------------
// Load current classification from Custom XML
// ---------------------------------------------------------------------------

async function loadCurrentClassification(): Promise<void> {
  try {
    const { classification } = await readExistingClassification();
    updateBadge(classification);
  } catch {
    // First run or no classification yet — that's fine.
    updateBadge(null);
  }
}

// ---------------------------------------------------------------------------
// Apply classification workflow
// ---------------------------------------------------------------------------

async function onApplyClassification(): Promise<void> {
  hideError();
  downgradeSection.hidden = true;
  fingerprintSection.hidden = true;

  const newLevel = selectEl.value as ClassificationLevel;
  if (!newLevel) return;

  applyBtn.disabled = true;
  applyBtn.textContent = "Applying…";

  try {
    // 1. Read current classification.
    const { classification: currentLevel, xmlPartId } =
      await readExistingClassification();

    // 2. Check for downgrade.
    let downgradeToken: string | undefined;
    if (currentLevel && isDowngrade(currentLevel, newLevel)) {
      const info = generateDowngradeToken();
      downgradeToken = info.token;

      // Show warning in the UI.
      downgradeSection.hidden = false;
      downgradeDetails.innerHTML =
        `<div><strong>User:</strong> ${info.user}</div>` +
        `<div><strong>Time:</strong> ${info.timestamp}</div>` +
        `<div><strong>Token:</strong> ${info.token}</div>`;
    }

    // 3. Remove existing DLP XML part (if any).
    if (xmlPartId) {
      await deleteXmlPart(xmlPartId);
    }

    // 4. Write new DLP XML part.
    const xml = buildDlpXml(newLevel, downgradeToken);
    await addXmlPart(xml);

    // 5. Update the UI badge.
    updateBadge(newLevel);

    // 6. Embed zero-width forensic fingerprint.
    try {
      const mockUser = "jdoe@mock.com";
      const timestamp = new Date().toISOString();
      const payload = `${mockUser}|${timestamp}`;

      const resultMsg = await embedFingerprint(payload);
      fingerprintSection.hidden = false;
      fingerprintDetails.textContent = resultMsg;
    } catch (fpErr: unknown) {
      // Fingerprinting is best-effort — don't block the classification.
      const msg =
        fpErr instanceof Error ? fpErr.message : String(fpErr);
      fingerprintSection.hidden = false;
      fingerprintDetails.textContent = `Fingerprint skipped: ${msg}`;
    }
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    showError(`Failed to apply classification: ${msg}`);
  } finally {
    applyBtn.disabled = false;
    applyBtn.textContent = "Apply Classification";
  }
}

// ---------------------------------------------------------------------------
// UI helpers
// ---------------------------------------------------------------------------

function updateBadge(level: ClassificationLevel | null): void {
  if (!level) {
    currentBadge.textContent = "Unclassified";
    currentBadge.className = "status-badge unclassified";
    return;
  }

  currentBadge.textContent = level;

  // Map classification to a CSS class.
  const cssMap: Record<ClassificationLevel, string> = {
    Public: "public",
    Internal: "internal",
    Confidential: "confidential",
    "Strictly Confidential": "strictly-confidential",
  };
  currentBadge.className = `status-badge ${cssMap[level] ?? "unclassified"}`;
}

function showError(message: string): void {
  errorSection.hidden = false;
  errorMessage.textContent = message;
}

function hideError(): void {
  errorSection.hidden = true;
  errorMessage.textContent = "";
}

// Make classification levels available for possible future extension.
export { CLASSIFICATION_LEVELS };
