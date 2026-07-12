---
name: verify
description: Verify the Tanrak resident portal (static index.html) end-to-end in headless Chromium.
---

# Verifying the Tanrak resident portal

Single static file: `index.html` at the repo root. No build step. Surface is GUI — drive it with Playwright against the pre-installed Chromium.

## Handle

```bash
cd <scratchpad> && npm init -y && npm install playwright-core
```

Launch with the system browser (do NOT run `playwright install`):

```js
const { chromium } = require('playwright-core');
const browser = await chromium.launch({ executablePath: '/opt/pw-browsers/chromium', args: ['--no-sandbox'] });
await page.goto('file:///home/user/Tanrak-/index.html', { waitUntil: 'domcontentloaded' });
```

## Gotchas

- The sandbox proxy **blocks images.unsplash.com** (403 on CONNECT). Intercept with `ctx.route('**/images.unsplash.com/**', ...)` and fulfill with SVG gradients so screenshots look real. Google Fonts may also fail — serif falls back to Georgia, which is fine to verify against.
- Headless software compositing **drops the frosted nav background** (`backdrop-filter`) when it overlays the giant sticky amenities image. Computed styles are correct; it renders fine in real browsers. Verify the `.is-solid` class + computed `backgroundColor`, not pixels, for that check.
- Use `waitUntil: 'domcontentloaded'` + fixed waits, never `networkidle` (blocked CDN requests hang it).

## Flows worth driving

1. Language switcher: `.lang-btn[data-lang=th|ru|en]` → nav/hero text changes, `<html lang>` updates, choice persists via localStorage across reload.
2. Login gate: booking/announcements/documents blurred + `inert` pre-login; any credentials in `#loginForm` unlock (`body.is-authed`); logout via `#navAuthBtn` re-locks.
3. Booking: pick `.fac-card`, fill `#bkDate`, click a `.slot`, submit → `#bkConfirm.is-on` with summary. Empty submit → `#bkError.is-on`.
4. Pinned amenities: active `.am-img` index must track scroll progress through `#amPin` — test with instant jumps to 10/50/95% depth, expect panels 0/1/2.
5. Mobile 390px: hamburger menu, no horizontal overflow.
6. `prefers-reduced-motion: reduce`: content visible, counters instant.
