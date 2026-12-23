# Development notes


A portfolio home page plus five working demo landing pages in different styles. Every page is responsive and switches between **English, Polish and Russian**.

| Demo | Style | Highlights |
|---|---|---|
| [`projects/shawarma-ai`](../projects/shawarma-ai/) | Bold street food | **AI chat assistant** (Google Gemini, free tier), streamed replies, menu filters |
| [`projects/sortroom`](../projects/sortroom/) | Warm paper, serif headings, the orange dot marks what needs an answer | CRM that runs in the browser: mail, tasks, Excel comparison, reports, templates, shortcuts |
| [`projects/studio-sage`](../projects/studio-sage/) | Calm, rounded, sage + beige | Design studio, soft cards, enquiry form |
| [`projects/vet-clinic`](../projects/vet-clinic/) | Friendly, green + beige | Vet clinic, SVG illustration, online booking with time slots |
| [`projects/law-firm`](../projects/law-firm/) | Navy + gold, serif | Law firm, animated counters, consultation form with consent |
| [`projects/medical-consulting`](../projects/medical-consulting/) | Clean white + teal | Healthcare consulting, KPI dashboard hero, case studies |

All businesses are fictional. Each demo has a fixed top bar with a DEMO label, "All projects" and previous/next links.

## Tech

- Plain HTML, CSS and JavaScript — no build step.
- `shared/i18n.js` — EN/PL/RU switcher. Texts live in each page's `translations.js`.
- `shared/common.js` — demo bar, demo-button placeholders (call/email/data-stub show a note), mobile menu, scroll animations, counters, demo forms.
- `api/chat.js` — Vercel serverless function for the AI chat. Uses the official `@google/genai` SDK (Gemini) and streams the answer. The site never names the model to visitors.
- `api/contact.js` — delivers the home page contact form to your inbox via [Resend](https://resend.com).
- Photos live in each demo's `img/` folder. Home page project covers are screenshots of each demo's first screen (`assets/covers/`); set `COVER_MODE = "photos"` in `assets/main.js` to use the photos instead.
- `projects/shawarma-ai/menu.js` — one menu file used by the page, the demo answers and the AI system prompt.

### Sortroom (the CRM demo)

Everything runs in the browser, there is no server part and nothing is uploaded.

- `data.js` — invented clients, letters and tables. Keep it that way: no real client data in this public repository.
- `checks.js` — the rules: errors inside a file, trust checks for system exports, comparison of a client's table with the system.
- `xlsx.js` — reads .xlsx/.csv and writes .xlsx without libraries.
- `app.js` — state, views and keyboard shortcuts; `translations.js` — interface texts.
- Only the personal to-do list is saved (`localStorage`); the rest resets on reload.

## Run locally

```bash
npm install
npm run dev
```

Open http://localhost:3000.

Without API keys the chat runs in **demo mode** (keyword-based answers in EN/PL). To use real AI, copy `.env.example` to `.env` and add a key:

```bash
GEMINI_API_KEY=...   # free key from https://aistudio.google.com/apikey
```

Optional settings:

- `GEMINI_MODEL` — default `gemini-3.5-flash-lite` (fast, on the free tier). Free-tier prompts may be used by Google to improve its products — fine for a demo with a fictional menu.
- Each visitor can send 15 messages per 10 minutes; history is capped at 12 messages to keep requests small.

Keys stay on the server and are never sent to the browser. `.env` is in `.gitignore`.

## Deploy (GitHub → Vercel)

1. Push this repository to GitHub.
2. On [vercel.com](https://vercel.com): **Add New → Project → Import** the repository. Framework preset: **Other**. No build command is needed. Click **Deploy**.
3. For real AI answers: **Project → Settings → Environment Variables**, add `GEMINI_API_KEY`, then **Deployments → Redeploy**.
4. For the contact form: create a free account at resend.com, create an API key and add `RESEND_API_KEY` and `CONTACT_TO_EMAIL` (your Resend account email) the same way, then redeploy. Until then the form shows an error, or opens the visitor's email app if you filled in `CONTACT.email`.

After that, every `git push` to `main` deploys automatically.

## Protection against abuse

The repository is public, so nothing private lives in the code:

- API keys and the inbox address (`CONTACT_TO_EMAIL`) exist only in Vercel's environment variables.
- `/api/chat` and `/api/contact` only accept requests from this site's own pages, and are rate-limited
  per visitor (chat: 15 messages / 10 min; form: 3 messages / hour) plus a daily cap for the whole site
  (`CHAT_DAILY_LIMIT`, default 300; form: 50). Shared logic: `api/_guard.js`.
- The chat's system prompt keeps the model on topic, history is capped at 12 messages and answers at 1,500 tokens.
- The chat uses Gemini's free tier, which has no billing at all: when the free quota runs out the chat
  simply switches to its built-in demo answers. Keep the Google AI Studio project on the free tier
  (don't attach a billing account) so it can never cost money.

## Personalise

- Name and role: `owner` in [`assets/translations.js`](../assets/translations.js) (currently **ArTT**).
- Public email, Telegram and WhatsApp buttons: `CONTACT` at the top of [`assets/main.js`](../assets/main.js). Empty values are hidden.
