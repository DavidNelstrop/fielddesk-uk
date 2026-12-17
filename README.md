# FieldDesk UK v2 — Automated Barchart + AHDB Futures App (£0/month)

Hosts your private UK farm mobile app on **GitHub Pages** and automatically updates all 4 multi-month futures curves 3 times every weekday via **GitHub Actions**:

- **UK Feed Wheat (£/t):** Barchart `LW*0` (ICE London) -> AHDB automatic fallback
- **Paris Milling Wheat (€/t -> live £/t):** Barchart `ML*0` (Euronext) -> AHDB automatic fallback
- **Paris Rapeseed / OSR (€/t -> live £/t):** Barchart `XR*0` (Euronext) -> AHDB automatic fallback
- **ICE White Sugar #5 ($/t -> live £/t):** Barchart `SW*0` (ICE London) -> Yahoo `SB=F` fallback

Plus live GBP/EUR & GBP/USD FX (Frankfurter), UK farming RSS news with auto-tags, and Open-Meteo grain-store fan-cooling weather.

**Privacy:** Your Grain Store bays, tonnages, targets, and basis settings live *only* inside your phone's private browser storage—never pushed to GitHub.

---

## 5-Minute Setup

1. **Create a free Public repo** on https://github.com named `fielddesk-uk`.
2. **Unzip & upload everything** inside `fielddesk-uk-auto-v2/` (make sure hidden files are visible so `.github/workflows/update-prices.yml` is included: Windows **View -> Show -> Hidden items**; Mac `Cmd + Shift + .`). Commit changes.
3. **Turn on GitHub Pages:** **Settings -> Pages -> Branch: `main`, Folder: `/ (root)` -> Save**. Wait ~60s for your live HTTPS link (`https://YOUR-USERNAME.github.io/fielddesk-uk/`).
4. **Enable workflow writes:** **Settings -> Actions -> General -> Workflow permissions -> Read and write permissions -> Save**.
5. **Run first sync:** **Actions -> Update UK Grain Futures (Barchart + AHDB) -> Run workflow**. Runs automatically thereafter at 08:15, 13:15, and 18:15 UTC Mon-Fri.
6. **Add to Phone Home Screen:** Open your GitHub Pages link on your phone -> **Share -> Add to Home Screen** (iPhone Safari) or **⋮ -> Install app** (Android Chrome).
