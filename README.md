# Tanrak Condominium — Resident Portal

A private resident portal for **Tanrak**, a sea-view condominium in Rawai, Phuket — built as a single self-contained page in the style of a boutique resort: serif typography, warm sand palette, and Apple-style scroll-driven motion.

## Viewing

Open `index.html` in any browser — no build step, no dependencies.

## Publishing (one click)

A deployment workflow is already included. To take the portal live at `https://sleepper-art.github.io/Tanrak-/`:

1. Open the repository's **Settings → Pages**.
2. Under *Build and deployment*, set **Source** to **GitHub Actions**.
3. Go to the **Actions** tab → *Deploy to GitHub Pages* → **Run workflow** (afterwards every push deploys automatically).

Until Pages is enabled, the workflow runs green and simply skips the deploy step.

## Features

- **Trilingual** — English / ไทย / Русский, switchable from the nav and footer; the choice persists between visits.
- **Scroll motion** — full-screen hero that fades as you scroll, pinned amenities showcase with crossfading imagery, parallax photography, count-up stats, staggered reveals. Respects `prefers-reduced-motion`.
- **Resident login** (front-end demo — any email/password works) gating the portal sections.
- **Facility booking** — pool cabana, gym slot, or common lounge with date and time selection and a confirmation state; bookings are remembered for the browser session and can be cancelled.
- **Evening mode** — a moon/sun toggle in the nav shifts the palette to deep navy and warm gold; the choice persists between visits.
- **Photo gallery** — a horizontal scroll-snap carousel with prev/next controls.
- **Weather chip** — mock Rawai beach conditions in the hero (temperature, condition and sea temperature vary with the time of day).
- **Announcements, documents, contact & management** sections with a message form.

Photography is loaded from Unsplash; if an image cannot load, it degrades to a soft gradient rather than a broken frame.
