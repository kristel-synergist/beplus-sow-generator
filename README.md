# BePlus SOW Generator — Netlify (Free Tier)

A self-service web app that generates BePlus Statement of Work documents.
The user fills in a short form, Gemini AI researches the role and builds the
job description, and a fully formatted Word document downloads to their browser.

**Total ongoing cost: $0/month** (Netlify free tier + Gemini free tier)

## Architecture

```
Browser  ──POST──▶  Netlify Function  ──▶  Gemini 1.5 Flash (free)
                          │
                          ▼
                    .docx generated and returned to browser as download
```

## File structure

```
netlify-sow-app/
├── netlify.toml                       # Netlify build config
├── package.json                       # Node dependencies (docx)
├── public/
│   └── index.html                     # The form (static)
└── netlify/functions/
    └── generate-sow.js                # Gemini call + .docx generation
```

---

## One-time setup (about 10–15 minutes)

### 1. Get a free Gemini API key

1. Go to **https://aistudio.google.com/apikey**
2. Sign in with your Google account
3. Click **Create API key**
4. Copy the key (looks like `AIzaSy...`)
5. Keep it somewhere safe — you'll paste it into Netlify in step 4

Free tier limits: 15 requests/minute, 1,500 requests/day. More than enough.

### 2. Put the project on GitHub

Option A — GitHub Desktop (easiest):
1. Download https://desktop.github.com if you don't have it
2. **File → Add Local Repository** → pick this `netlify-sow-app` folder
3. Click **Publish repository** (keep it private if you prefer)

Option B — Command line:
```bash
cd netlify-sow-app
git init
git add .
git commit -m "Initial BePlus SOW Generator"
gh repo create beplus-sow-generator --private --source=. --push
```

### 3. Connect Netlify

1. Go to **https://netlify.com** → Sign up (free) with your GitHub account
2. On the dashboard, click **Add new site → Import an existing project**
3. Choose **GitHub** → authorize → pick the `beplus-sow-generator` repo
4. Build settings are auto-detected from `netlify.toml` — just click **Deploy**
5. Wait ~1 minute for the first deploy. You'll get a URL like
   `https://radiant-falcon-12345.netlify.app`

### 4. Add your Gemini key

1. In your Netlify site → **Site configuration → Environment variables**
2. Click **Add a variable**
3. Key: `GEMINI_API_KEY`
4. Value: paste the key from step 1
5. Save, then **Deploys → Trigger deploy → Deploy site** to pick up the new env var

### 5. Try it

Open your Netlify URL, fill in the form, click **Generate SOW**.
The `.docx` will download to your computer.

---

## Optional: custom domain

In Netlify → **Domain management → Add a domain** → follow the wizard.
Free SSL is included.

Example: `sow.beplus.com` instead of `radiant-falcon-12345.netlify.app`.

---

## Running locally for development

```bash
npm install -g netlify-cli
cd netlify-sow-app
npm install
# Create .env file with GEMINI_API_KEY=your_key_here
echo "GEMINI_API_KEY=AIzaSy..." > .env
netlify dev
```

Then open `http://localhost:8888`.

---

## Customizing

**Update the rate card** — edit `RATES` in two places:
- `public/index.html` (the form display)
- `netlify/functions/generate-sow.js` (the back-end calculation)

**Update default signers / governing doc** — edit the default values in
`public/index.html` under the "Governing document & signatures" section.

**Change the AI model** — in `generate-sow.js`, swap `gemini-1.5-flash` for
`gemini-1.5-pro` (higher quality, still free at lower limits) or
`gemini-2.0-flash` (newer).

**Add more currencies** — add an entry to `RATES` in both files, and add a
`.ccy` block to the currency grid in the form.

---

## Troubleshooting

**"GEMINI_API_KEY env var not set"**
You added the env var but forgot to redeploy. Go to Deploys → Trigger deploy → Deploy site.

**Function times out**
Netlify free tier has a 10-second timeout. The function normally finishes in
3–6 seconds. If you see timeouts, it's usually Gemini being slow that minute;
try again.

**The .docx looks plain**
Make sure you didn't accidentally skip the dependency install. In Netlify →
Deploys → click the latest deploy → check the build log for the `npm install`
step.

**I want to archive every SOW automatically**
Add Netlify Blobs to the function — when the docx is built, write it to Blobs
before returning. Or wire it to Google Drive with a webhook.

---

## Costs at a glance

| Resource | Free tier limit | Your usage at 100 SOWs/mo |
|---|---|---|
| Netlify bandwidth | 100 GB/mo | < 0.01 GB |
| Netlify build minutes | 300 min/mo | ~2 min |
| Netlify function invocations | 125,000/mo | 100 |
| Gemini 1.5 Flash | 1,500 req/day | ~3/day |

You'd need to generate **thousands of SOWs per month** before hitting any free
tier limit.
