# Executive Raw Material & Production Planning Dashboard

Multi-plant raw material demand aggregation and 8-week stock run-out risk analysis dashboard with Excel (`.xlsx`, `.xls`, `.csv`) upload and summary export.

## Host on GitHub Pages

This project is pre-configured for **GitHub Pages** (`base: './'` in `vite.config.ts` and an automated workflow in `.github/workflows/deploy.yml`).

1. Create a new repository on GitHub and push this project to the `main` branch:
   ```bash
   git init
   git add .
   git commit -m "Initial commit: Raw Material Planning Dashboard"
   git branch -M main
   git remote add origin https://github.com/<your-username>/<your-repo>.git
   git push -u origin main
   ```
2. Open your repository on GitHub and go to **Settings → Pages**.
3. Under **Build and deployment → Source**, select **GitHub Actions**.
4. Your site will automatically build and deploy to:
   `https://<your-username>.github.io/<your-repo>/`

## Local Development

```bash
npm install
npm run dev
```

To create a production build locally:

```bash
npm run build
```
