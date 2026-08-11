# Scale100x ROI Intelligence

Vercel-ready Next.js source for the interactive FreshBrew QSR ROI dashboard.

## Deploy on Vercel

1. Extract this ZIP.
2. Push the extracted folder to a GitHub repository, or import the folder with the Vercel CLI.
3. In Vercel, choose **Add New → Project** and import the repository.
4. Keep the detected framework as **Next.js** and the root directory as `./`.
5. Click **Deploy**. No environment variables or database are required.

## Run locally

```bash
npm install
npm run dev
```

Open `http://localhost:3000`.

## Production check

```bash
npm run build
npm start
```

The model is intentionally client-side and uses illustrative FreshBrew assumptions. Calculations, scenario controls, charts, JSON export, responsive behavior, and adverse economic states are included.
