# cartdunedin.net — GitHub Pages deploy

Static site for CartDunedin: promo home + privacy policy + support + terms.

## Files
- `index.html` — promo home (launch splash, hero, screenshot strip, 6 feature cards, approved-crossings list, social placeholders, footer)
- `privacy-policy.html` · `support.html` · `terms.html`
- `assets/emblem.png`, `assets/appicon.png`
- `assets/screens/` — home-page screenshots (iPhone 18 Pro simulator; captured with the app repo's `scripts/appstore-screenshots.sh` desk-replay drive)
- `assets/splash/` — launch splash: the app's loading animation (`design_handoff_cartdunedin_splash/brand/splash-animation.mp4`, first 5.4 s, square-cropped to 720 px at ~1.1 Mbps) and its first-frame poster. Plays once per browser session; skipped when the visitor prefers reduced motion; click or any key skips it
- `CNAME` — custom domain (`cartdunedin.net`) — must live at the site root

## Deploy (dunedin-cart-docs repo)
1. Copy everything in this folder to the repo location you'll serve from:
   - simplest: repo **root**, or `docs/` if you prefer keeping the root clean
2. GitHub repo → Settings → Pages → Source: **Deploy from a branch** → `main`, folder `/` (root) or `/docs` to match step 1
3. DNS at GoDaddy (My Products → cartdunedin.net → **DNS** → Manage DNS):
   - **Delete** the default "Parked" A record on `@` if present (and any "Domain forwarding")
   - Add **4 A records** — Name `@`, TTL default (1 hour), one per value:
     - `185.199.108.153`
     - `185.199.109.153`
     - `185.199.110.153`
     - `185.199.111.153`
   - Add **1 CNAME record** — Name `www`, Value `jwoodynj-spec.github.io`
   - No other records needed; leave existing MX/TXT (email etc.) untouched
4. Back in Settings → Pages: enter `cartdunedin.net` as the custom domain (it reads the CNAME file), wait for the DNS check, then tick **Enforce HTTPS** (cert takes a few minutes to issue; GoDaddy DNS usually propagates in ~15 min, can take up to 48 h)

## After launch (placeholders to swap)
- `index.html` hero CTA: replace `href="#"` with the App Store URL (search "Swap this href")
- Social chips in the footer: replace the four `href="#"` with real profile URLs
- App + App Store Connect: set Privacy URL → `https://cartdunedin.net/privacy-policy.html`, Support URL → `https://cartdunedin.net/support.html`

## Notes
- Pages are plain static HTML — no build step, no Jekyll needed. Add a `.nojekyll` file if GitHub ever tries to process them.
- Have a lawyer review `terms.html` and `privacy-policy.html` before wide release.
