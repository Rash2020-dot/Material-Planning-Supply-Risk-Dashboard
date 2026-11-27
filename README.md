# Executive Raw Material & Production Planning Dashboard

Multi-plant raw material demand aggregation and 8-week stock run-out risk analysis dashboard with Excel (`.xlsx`, `.xls`, `.csv`) upload and summary export.

## Host on GitHub Pages

This repository works with **any** GitHub Pages setting:

1. Push all files to your GitHub repository (`main` branch).
2. Go to **Settings → Pages**:
   - **Recommended (Fastest):** Under **Build and deployment → Source**, choose **Deploy from a branch**, select **`main`** and **`/docs`** (or **`/ (root)`** — it automatically opens the pre-built site in `docs/`), then click **Save**.
   - **Or via GitHub Actions:** Under **Source**, choose **GitHub Actions** to automatically rebuild on every push to `main`.
3. Click **Visit site** once deployment finishes.

## Local Development

```bash
npm install
npm run dev
```

To rebuild both `dist/` and `docs/` after editing source code:

```bash
npm run build
```
