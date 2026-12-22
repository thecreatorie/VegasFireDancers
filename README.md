# 🔥 Vegas Fire Dancers

**The premier weekly fire flow jam in Las Vegas, NV.**

> *Funded by [Fund the Flow Arts](https://fundtheflowarts.org) • Sponsored by [Pyrotechnique](https://pyrotechnique.com)*

---

## About

Vegas Fire Dancers is a free, weekly community gathering for fire performers and flow artists of all skill levels. We meet every Sunday night in Las Vegas, NV to spin, learn, and grow together — always with safety as our top priority.

## Naming Convention

- **Brand name:** Vegas Fire Dancers
- **Logo text:** "Vegas Fire Dancers" (never "Las Vegas Fire Dancers")
- **Location references:** Always "Las Vegas, NV" in body copy, metadata, and taglines
- **Social handles:** @VegasFireDancers
- **Never use:** VFD, LVFD, or any abbreviation — use the flame-dancer logo mark for compact spaces

## 🌐 Website

This repository hosts the Vegas Fire Dancers website via **GitHub Pages**.

### Quick Deploy

1. Fork or clone this repository
2. Go to **Settings → Pages**
3. Set source to **Deploy from a branch** → `main` → `/ (root)`
4. Your site will be live at `https://yourusername.github.io/vegas-fire-dancers/`

### Custom Domain (Optional)

1. Purchase a domain (e.g., `vegasfiredancers.com`)
2. Add a `CNAME` file to the repo root containing your domain
3. Configure DNS:
   - `A` records pointing to GitHub Pages IPs (185.199.108-111.153)
   - `CNAME` record for `www` pointing to `yourusername.github.io`
4. Enable HTTPS in Settings → Pages

## 📁 Repository Structure

```
├── index.html              # Main website (single-page, logos embedded)
├── feedback.html           # Jam feedback page (vegasfiredancers.com/feedback)
├── apps-script-backend.js  # Google Apps Script behind both forms
├── README.md               # This file
├── CNAME                   # Custom domain (add when ready)
└── assets/
    ├── logo-mark.png       # Flame-dancer mark (square, for avatars)
    ├── logo-full.png       # Full lockup with wordmark
    └── photos/             # Event photography
```

## 🎨 Brand Colors

| Color | Hex | Usage |
|-------|-----|-------|
| Midnight Black | `#0A0A0A` | Primary background |
| Ember Orange | `#FF4500` | Primary accent, CTAs |
| Flame Orange | `#FF6B35` | Secondary accent |
| Amber Glow | `#FFB347` | Warm highlights |
| Gold Spark | `#FFC857` | Premium accents |
| Safety Green | `#2ECC71` | Safety content only |

## 🔤 Typography

| Usage | Typeface | Weight |
|-------|----------|--------|
| Display / Headlines | Rajdhani | Bold (700) |
| Body / UI | Outfit | Regular (400), Semi (600) |
| Accent / Labels | Space Mono | Regular (400) |

## 📱 Social Media

- **Instagram:** [@VegasFireDancers](https://instagram.com/VegasFireDancers)
- **Facebook:** [Vegas Fire Dancers](https://facebook.com/VegasFireDancers)
- **TikTok:** [@VegasFireDancers](https://tiktok.com/@VegasFireDancers)
- **YouTube:** [Vegas Fire Dancers](https://youtube.com/@VegasFireDancers)

## 🏷️ Hashtags

**Primary:** `#VegasFireDancers` `#VegasFireJam` `#VegasFlowArts`
**Community:** `#FlowArts` `#FireFlow` `#FireCommunity` `#SpinLife`
**Safety:** `#SafeSpins` `#FireSafety` `#ResponsibleFlow`
**Location:** `#LasVegas` `#VegasNights` `#VegasArts`

## ✏️ Customization

### Update Event Details
Edit `index.html` and find the `#schedule` section to update day/time/location.

### Update Jam Dates
Edit the `JAM_DATES` list near the bottom of `index.html` (format `YYYY-MM-DD`). The schedule and the request form both read from it, and past dates drop off on their own.

### Rules
The jam rules live in the `#rules` section of `index.html`.

### Request Form
The "Request to Come" form posts to the Google Apps Script in `apps-script-backend.js`, which logs the request and texts Caroline. Setup steps are at the top of that file.

### Feedback Page
`feedback.html` (live at `/feedback`) lets people who have been to a jam leave up to 1,500 characters about it, with their name and, optionally, an Instagram handle, a link to an Instagram post from a jam, and one photo. It explains that the feedback goes to Fund the Flow Arts and asks people to focus on education, safety and community. It posts to the same Google Apps Script project, through its own deployment named "feedback", which adds each one to the "Feedback" tab of the Google Sheet (created automatically the first time) and emails Caroline. A photo is shrunk in the browser, saved to the "Vegas Fire Dancers Feedback Photos" folder in the script owner's Google Drive (private until shared), linked from the sheet's Photo column, and also attached to that email. The request form keeps using its original deployment. The character limit is set in two places: `maxlength` and `MAX_CHARS` in `feedback.html`, and `FEEDBACK_MAX_CHARS` in the feedback block at the bottom of `apps-script-backend.js`.

### Connect Email Signup
Replace the `onclick` alert in the signup form with your Mailchimp embed code.

## 🔒 Safety First

Every jam in Las Vegas, NV includes:
- Trained safety spotters with fire blankets and extinguishers
- Designated fuel station away from spin zone
- First aid supplies including burn care
- Mandatory safety briefing for new attendees
- No alcohol at fire night

## 📄 License

© 2026 Vegas Fire Dancers. Las Vegas, NV. All rights reserved.

---

*Built with ❤️‍🔥 for the Las Vegas, NV fire arts community.*
