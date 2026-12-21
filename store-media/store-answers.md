# Store listing answers

What was entered in the Chrome Web Store and Microsoft Edge Add-ons forms, for reuse on updates.
Long description: `description.txt`. Images: `out/` (rebuild with `node store-media/make.mjs`).
Upload zip: `dist/vine-etv-analyzer-<version>.zip` (manifest.json at the top; leave out `tests/` and `README.md`).

Chrome Web Store item ID: `ljfgbhlpblmfdnhmlppnpfbgpmjnnafo`
Store page (once published): https://chromewebstore.google.com/detail/ljfgbhlpblmfdnhmlppnpfbgpmjnnafo

Edge store ID: `0RDCKC24F8K3`
Edge product ID: `b9dd254a-9c09-408a-ac14-dd0f2e8ffa6b` (the ID the Edge Add-ons publish API uses)
Edge store page: https://microsoftedge.microsoft.com/addons/detail/<Edge extension ID>. The Edge
extension ID is a different, 32-letter ID that Partner Center shows once the extension is published.

## URLs

| Field | Value |
|---|---|
| Homepage / website | https://baylandblue.com/vineetv/ |
| Support | https://baylandblue.com/vineetv/help.html |
| Privacy policy | https://baylandblue.com/vineetv/privacy.html |
| Official URL (Chrome) | https://baylandblue.com (only offered if verified in Google Search Console) |
| Support email | support@baylandblue.com |

## Single purpose (Chrome)

Vine ETV Analyzer helps Amazon Vine members track their Vine limit: it adds up the fair market value of their own recent Vine orders over a rolling window, shows whether Vine claiming is paused, and projects the date their total falls back under the limit they set.

## Permission justifications

**storage**

Saves the Vine orders the extension has read, the last claim-status check and the user's settings in chrome.storage.local, so the dashboard opens on the last results without contacting Amazon again. Nothing is sent anywhere.

**Host permission (https://www.amazon.com/\*)**

When the user presses "Refresh from Amazon", the extension reads the user's own Vine Orders pages (amazon.com/vine/orders) to get each order's date and fair market value, and the Vine items page (amazon.com/vine/vine-items) to see whether claiming is paused. It reads no other pages and runs nothing in the background.

Notes: Chrome ignores the path in a host permission, so narrowing it to `/vine/*` changes nothing. The
host permission triggers Chrome's "may require an in-depth review" warning; that is expected.

**Remote code:** No, I am not using remote code. All code is in the package; fetched Amazon pages are only parsed as data.

## Data usage (Chrome)

- Collected: **Website content** only (order date, product name, ASIN and fair market value read from the user's Vine Orders pages). Everything else unticked.
- All three certifications ticked: no selling or transferring data to third parties; no use unrelated to the single purpose; no use for creditworthiness or lending.
- Edge "accesses, collects or transmits personal information": Yes (makes the privacy policy URL required).

## Test instructions / notes for certification

Amazon Vine is invite-only, so no test account can be provided. To review all features without one:
1. Click the extension's toolbar button. The dashboard opens in a new tab.
2. Click "Try with sample data". The dashboard fills with made-up Vine orders, marked as sample data.
3. Change the settings on the left (window length, block limit, warning level, base date) and watch the totals, chart and tables update.
With a regular Amazon account (not in Vine), "Refresh from Amazon" shows: "The Vine Orders page did not show an orders table. Is this account in Vine?" This is expected. Without an Amazon sign-in, it asks you to sign in.
The extension only reads amazon.com/vine/orders and amazon.com/vine/vine-items, only when Refresh is pressed, and stores the results locally.

## Listing details

- Category: Shopping (or Productivity)
- Short description (Edge): See your rolling Amazon Vine fair market value total and the day you drop back under the limit.
- Search terms (Edge, max 7 terms, 30 chars each, 21 words total): Amazon Vine; Vine ETV; Vine limit tracker; fair market value; Vine Voices; ETV calculator; Vine claiming paused
- Markets: United States (works with amazon.com only)
- Mature content: No. Price: free.

## Images (`out/`)

| File | Use |
|---|---|
| screenshot-1-over-limit.png, screenshot-2-tables.png, screenshot-3-warning-dark.png | Screenshots, 1280×800 (both stores) |
| promo-small-440x280.png | Small promo tile (both stores) |
| promo-marquee-1400x560.png | Marquee / large promo tile (both stores) |
| store-icon-128.png | Chrome store icon: 96px artwork with 16px padding |
| edge-logo-300.png | Edge store logo, 300×300 |

## On every update

1. Raise `version` in `extension/manifest.json`.
2. Rebuild the zip and upload it to both stores.
3. If permissions change, update the justifications above, `description.txt`, and the privacy policy on baylandblue.com.
