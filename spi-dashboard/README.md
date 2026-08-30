# School Performance Intelligence Dashboard

## Run locally
1. Install Node.js 18+ from https://nodejs.org
2. In this folder, run:
   npm install
   npm run dev
3. Open the printed local URL (usually http://localhost:5173)

## Deploy to the web (free options)
### Vercel (recommended, easiest)
1. Push this folder to a GitHub repo (or use `npx vercel` directly from this folder)
2. Go to vercel.com -> New Project -> import the repo
3. Framework preset: Vite. Build command: `npm run build`. Output dir: `dist`
4. Deploy — you'll get a live URL like your-app.vercel.app

### Netlify
1. Run `npm run build` locally (creates a `dist` folder)
2. Go to netlify.com -> Add new site -> Deploy manually -> drag in the `dist` folder
   (or connect the GitHub repo with build command `npm run build`, publish dir `dist`)

### GitHub Pages
1. `npm install -D gh-pages`
2. Add to package.json scripts: `"deploy": "vite build && gh-pages -d dist"`
3. Set `base: "/your-repo-name/"` in vite.config.js
4. `npm run deploy`
