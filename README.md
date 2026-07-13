# dunedin-cart-docs

Public site for CartDunedin: promo home, Privacy Policy, Support, and Terms
pages, served via GitHub Pages at the custom domain **cartdunedin.net**.
Kept as a separate, public, docs-only repo so the app's private source repo
doesn't need to be made public just to get these pages a stable URL.

Plain static HTML — no build step, no Jekyll (see `.nojekyll`). `index.html`,
`privacy-policy.html`, `support.html`, `terms.html`, and `assets/` are the
final designed output; edit them directly rather than regenerating from a
template. `CNAME` must stay at the repo root — GitHub Pages reads it to
serve the custom domain.

`docs-archive/` holds the previous Jekyll-based site (Markdown +
`jekyll-theme-minimal`) this replaced — kept for history, not served.

Deployment notes (DNS records, launch-time placeholder swaps) are in
`DEPLOY.md`.
