# Security - Ingestion Webhook

The `doPost` webhook in `NPD Snapshot Daily.js` authenticates requests with an API key stored in Google Apps Script **Script Properties**. No key is committed to this repository.

## Setup

1. Open the Apps Script project bound to your spreadsheet.
2. Go to **Project Settings > Script Properties > Add script property**.
3. Add property `INGESTION_API_KEY` with a long random value (for example `openssl rand -hex 32`).
4. Save. The webhook fails closed with `Unauthorized: ingestion key not configured` until the property exists.
5. Send the key in the request body as `apiKey` (or `api_key`). Never put it in the URL or commit it to a repo.

## Rotate a previously exposed key

If a real key was ever hardcoded or shared in plain text, treat it as compromised:

1. Generate a new random key and set `INGESTION_API_KEY` in Script Properties.
2. Update the Chrome extension / mobile client configuration with the new key.
3. Re-deploy the web app (Deploy > Manage deployments > Edit > New version).
4. Confirm old requests are rejected.

## Tests

```bash
node tests/test-ingestion-security.js
```

The test loads the script in a mocked Apps Script sandbox and checks: no hardcoded key literals, missing configuration fails closed, wrong or missing key is rejected, correct key passes authentication, empty body returns an error envelope.
