# Pack 106 Boston Butt Fundraiser

An order page for Cub Scout Pack 106 (Homer, Ga.) Boston butt sale. Copied from `kevinsyork/troop106-fundraiser` on 2026-12-08; the code works the same way, so that repo's CLAUDE.md is the fuller reference.

- GitHub: https://github.com/kevinsyork/pack106-fundraiser (private)
- Hosting: Cloudflare Workers, Worker name `pack106-fundraiser` (Cloudflare account ID `a8bf1d7ae4eb485fbd23d89919c52213`)
- Live URL: https://pack106.ucheelodge.com, a Worker custom domain set in `wrangler.toml` under `routes`. Cloudflare creates the DNS record on deploy; nothing to register.
- Fallback URL: https://pack106-fundraiser.kevinsyork.workers.dev
- The root domain `ucheelodge.com` is reserved for a future Uchee Lodge site; don't attach it to this Worker.

## Sale details (2027)

- Pickup: Saturday, April 17, 2027, 3:00–4:00 PM, Uchee Lodge
- Price: $50 per butt
- Order numbers: `PK-0001`…
- Hard-coded in `public/index.html` (pickup strip, hero, closed banner, `price`) and in `sendConfirmationEmail` in `apps-script/Code.js` (text, HTML and calendar dates `20270417T150000/20270417T160000`). The sheet's `Products` tab holds the price the backend charges and the starting inventory.

## Look

Cub Scout blue `#003f87` (dark `#002855`, light `#1f63b5`, text `#0b4f9c`) and gold `#fdc116`, with dark-blue text on gold. Fonts: Nunito (body) and Fredoka (headings) from Google Fonts. The theme overrides are in the "PACK 106 THEME" block at the end of the first `<style>` in `public/index.html`. The same colors are used in `notify.html`, `Admin.html` and the emails in `Code.js` and `Notify.js`.

## How it works

- `public/` holds static files the Worker serves through the `ASSETS` binding. The hero is HTML/CSS text (`.text-hero`), not a photo; the Troop photo had "Troop 106" and "$40" baked in.
- `src/index.js` is the Worker: `GET /api/inventory`, `POST /api/order` and `POST /api/notify` are proxied to `APPS_SCRIPT_URL`; everything else is static.
- The backend is a Google Apps Script bound to the Pack's own Google Sheet (code in `apps-script/`). It stores orders, sends confirmation emails, and serves the admin page (`?page=admin`) and the notify list.
- Payment is by links on the confirmation screen. **The links are placeholders** in `PAYMENT_LINKS` near the top of the `<script>` block in `public/index.html`.

## First-time setup (not done yet)

1. Google Sheet: open the "Troop 106 - BB Fundraiser" sheet → File → Make a copy, name it "Pack 106 - BB Fundraiser". This copies the bound script too.
2. In the copy: delete all data rows (keep headers) in `Orders`, `Order Items` and `Notify List`. In `Products`, set the `BUTT` row's price (column C) to 50 and the starting inventory (column D).
3. Extensions → Apps Script in the copy. Note its script ID (Project Settings) and create `.clasp.json` here:
   `{"scriptId":"<id>","rootDir":"apps-script","scriptExtensions":[".js",".gs"],"htmlExtensions":[".html"],"jsonExtensions":[".json"],"filePushOrder":[],"skipSubdirectories":false}`
4. Project Settings → Script Properties: set a new `ADMIN_PASSWORD`.
5. `npx @google/clasp push` to replace the copied Troop code with this repo's code.
6. In the editor: Deploy → New deployment → Web app, execute as me, anyone can access. Authorize when asked. Copy the `/exec` URL into `APPS_SCRIPT_URL` in `wrangler.toml` and record the deployment ID below.
7. `npx wrangler deploy`. Check https://pack106-fundraiser.kevinsyork.workers.dev and https://pack106.ucheelodge.com, and `/api/inventory`.

## Opening the sale

Same four switches as the Troop site:
1. `wrangler.toml`: `ORDERS_OPEN = "true"`.
2. `apps-script/Code.js`: `const ORDERS_OPEN = true`.
3. `public/index.html`: remove the `orders-closed` class from `#orderPage` and remove the `.sale-closed` banner.
4. Fill in `PAYMENT_LINKS` with the Pack's links.
Then deploy the script (new version → update deployment) and the Worker.

## Deploying

- Worker: `npx wrangler deploy` (after `npx wrangler login`). Pushing to GitHub does not deploy.
- Script: `npx @google/clasp push` updates HEAD only. To go live: `npx @google/clasp create-version "description"`, then `npx @google/clasp update-deployment <live deployment ID> -V <version>`.
- Live deployment ID: `AKfycbyUDa_3O72YwkKT940oEA5dx0G_sj74ZBCLGjKoNcCIoxSvjRZIpMGMKFzlVg5LN2LE` (created 2026-12-08)

## Notes

- Notify list: `/notify`, stored in the Pack sheet's "Notify List" tab, sent from the admin page. Don't add Apps Script services that need new OAuth scopes.
- `apps-script/Index.html` is the legacy standalone order page and still embeds the Troop hero image; the live site doesn't use it.
- Don't submit test orders against the live Apps Script without checking with Kevin first.
