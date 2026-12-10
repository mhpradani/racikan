# Racikan 🌿

**Maharani Pradani's Recipe & Cooking Book**

*ra·ci·kan* (noun, Indonesian): a blend made by hand, with care. It comes from *meracik*, to mix and compose ingredients.

> Masak dengan hati, sajikan dengan cinta.
> *Cook with heart, serve with love.*

A 3D page-flip cookbook. It sits on a softly animated kitchen wallpaper, and its recipes come live from a Google Sheet.

## Files

| File | What it is |
|---|---|
| `index.html` | The book itself (served by GitHub Pages) |
| `Code.gs` | The Google Apps Script backend that lives inside the "Maharani's Cookbook" Google Sheet |
| `README.md` | This page |
| `manifest.webmanifest` | Lets phones add the book to the home screen as its own app |
| `apple-touch-icon.png`, `icon-192.png`, `icon-512.png`, `icon-maskable-512.png` | The home-screen icon (iPhone and Android) |

## How it works

1. **Google Sheet = the kitchen.** Recipes, ingredients, methods and settings live in the sheet tabs (Settings, Recipes, Ingredients, Method, Lists).
2. **Apps Script = the waiter.** `Code.gs` is deployed as a Web app. It serves the recipes as JSON and saves edits made in the book.
3. **This page = the book.** `index.html` reads the Web app URL in `CONFIG.API_URL` and turns every recipe into magazine-style pages.

## Adding or editing a recipe

- Open the book and press **Add recipe** or **Edit recipe**.
- Enter the **Editor Passcode**. You can find it in the sheet: *Settings* tab, or the **🌿 Racikan → Show the editor passcode** menu.
- Pick a layout (Classic, Editorial, Story, Green Band, Full Bleed). Add a photo, then ingredients (number + unit) and method steps. Each step uses a cooking verb such as boil, simmer or *tumis*, and that verb picks the icon.
- You can also type directly in the sheet. The book refreshes within about 2 minutes.

## If the backend code changes

In Apps Script: **Deploy → Manage deployments → ✏️ Edit → Version: New version → Deploy**. The `/exec` URL stays the same.

---
Book design · @tenrenti
