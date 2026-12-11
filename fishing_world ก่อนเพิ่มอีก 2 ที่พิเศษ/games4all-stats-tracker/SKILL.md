---
name: games4all-stats-tracker
description: Use when adding automatic Google Sheet play-statistics tracking to Games4all web games (supporting direct opens, PWA icons, bookmarks, and community portal returns without double-counting).
---

# Games4all Auto Google Sheet Stats Tracker

Use this pattern whenever a Games4all web game needs to record play counts to the shared Google Sheet (`statistics` tab) **automatically on game load**, even if the player opens the game directly (via PWA icon, bookmark, or direct link) instead of clicking from `index.html`.

## Endpoint & Payload
Send a `GET` request to the shared Google Apps Script Web App:
- Base URL: `https://script.google.com/macros/s/AKfycbyXDJunIJPDA3oaMlLxQwvDkhsKMo4q7dC5qioccxAxTBJ_sJ-vBMnRrbXQlfZaD7Kt/exec`
- Query parameters:
  - `game`: Exact game name shown in the community portal (e.g., `"Fishing World"`)
  - `agent`: `navigator.userAgent || ""`
  - `page`: `window.location.href`
  - `sheetname`: `"statistics"`

## Implementation Steps

### 1. Game Entry (`js/game.js` or main entry script)
Call `recordPlayStatOnce()` once when the game initializes (e.g., inside `DOMContentLoaded` / `start()`):

```js
function recordPlayStatOnce() {
  const STAT_KEY = "<game_prefix>_sheet_logged"; // e.g. "fw_sheet_logged"
  try {
    const nav = performance.getEntriesByType && performance.getEntriesByType("navigation")[0];
    if (nav && nav.type === "reload") return;
    if (sessionStorage.getItem(STAT_KEY) === "1") return;
    sessionStorage.setItem(STAT_KEY, "1");
  } catch (e) {}
  try {
    const url =
      "https://script.google.com/macros/s/AKfycbyXDJunIJPDA3oaMlLxQwvDkhsKMo4q7dC5qioccxAxTBJ_sJ-vBMnRrbXQlfZaD7Kt/exec" +
      "?game=" + encodeURIComponent("<GAME_NAME>") +
      "&agent=" + encodeURIComponent(navigator.userAgent || "") +
      "&page=" + encodeURIComponent(window.location.href) +
      "&sheetname=" + encodeURIComponent("statistics");
    fetch(url, { mode: "no-cors", keepalive: true }).catch(() => {});
  } catch (e) {}
}
```

Key behaviors:
- `mode: "no-cors"` works from any host (current server, GitHub Pages, localhost).
- `keepalive: true` ensures the request finishes even if the user closes the browser/app immediately after opening.
- `navigation.type === "reload"` + `sessionStorage` prevents double-counting on `F5` / page refresh.

### 2. "Back to Community" Button (`ui.js` or portal return handler)
Clear the `sessionStorage` flag right before navigating back to `../index.html` so that if the user returns to the portal and re-enters the game in the same tab, it counts as a new play session:

```js
try { sessionStorage.removeItem("<game_prefix>_sheet_logged"); } catch (e) {}
window.location.href = "../index.html";
```

### 3. Community Portal Button (`index.html`)
Remove `recordClickSheet('<GAME_NAME>');` from that game's button `onclick` in `index.html` so it does not double-count when launched from the portal:

```html
<button class="menu_button ..." onclick="location.href='<path_to_game>'">
  ...
</button>
```

### 4. Cache Busting
Bump `?v=...` on modified `.js` script tags in the game's HTML file.
