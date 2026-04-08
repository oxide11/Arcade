/**
 * Downgrade detection and tokenization.
 *
 * When a user lowers the classification of a document, we capture:
 *   - A mock SSO user identity
 *   - The current ISO-8601 timestamp
 * …and Base64-encode them into a DowngradeToken that is persisted inside the
 * DLP Custom XML Part for audit purposes.
 */

/** Mock SSO identity — in production this would come from Office SSO / MSAL. */
const MOCK_USER = "jdoe@mock.com";

export interface DowngradeInfo {
  user: string;
  timestamp: string;
  token: string;
}

/**
 * Generate a Base64-encoded downgrade token containing the user identity and
 * the current ISO timestamp.
 */
export function generateDowngradeToken(): DowngradeInfo {
  const timestamp = new Date().toISOString();
  const payload = `${MOCK_USER}|${timestamp}`;
  const token = btoa(payload);
  return { user: MOCK_USER, timestamp, token };
}
