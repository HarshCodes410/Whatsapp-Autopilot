# WhatsApp Autopilot

A clean, local-first WhatsApp Web messaging helper built for small retail shops.

Double-click a launcher to open a calm, light-mode dashboard in **Tab 1** alongside **WhatsApp Web** in **Tab 2** inside the same browser window — select contacts from Excel, personalize messages with `{name}`, set a safe wait timer, and move through contacts hands-free without tab clutter or repeated page reloads.

## Features

- **Single window, two tabs:** Keeps the dashboard in Tab 1 and reuses one single WhatsApp Web tab in Tab 2.
- **Zero-reload chat switching:** Switches chats in-place via WhatsApp Web search (falls back to direct URL only when needed).
- **Hands-free queue (even with Auto-Send off):**
  - **Auto-press Send OFF:** Opens each customer with the message ready — just press `Enter` (or click Send) and the next chat opens automatically after the timer.
  - **Auto-press Send ON:** Sends automatically with your chosen wait timer, with live **Next Now** and **Stop** controls.
- **Smart Excel reader:** Reads single-sheet or multi-sheet `.xlsx`/`.xls` files (auto-detects the `Customers` sheet and name/phone columns, strips `.0` floats, normalizes Indian numbers, skips invalid entries, and merges duplicates) without modifying your spreadsheet.
- **Sent tracking:** Marks sent contacts locally in `sent_history.json`, with individual **`Sent ×`** removal and a **`Clear All Sent Badges`** button (inline 2-click confirm).
- **Silent Windows launcher:** `run.bat` and `launcher.ps1` start the server cleanly in the background with no lingering command prompt window.
- **Light, clean UI:** Soft linen/white/sage palette with search, `All / Unsent / Sent` tabs, `Select All`, `Unselect All`, `Unsent All`, and a live message preview bubble.

## Setup (Windows)

1. Install Python dependencies:
   ```powershell
   python -m pip install -r requirements.txt
   ```
   *(Uses your installed Google Chrome or Microsoft Edge — no extra browser download required.)*

2. Put your Excel contact file (`.xlsx` or `.xls` with Name and Phone columns) in the project folder.

3. Launch the app:
   - Double-click **`run.bat`** (starts silently in the background and opens Tab 1).
   - Click **`Open WhatsApp Web`** once and scan the QR code — login stays saved locally in `whatsapp_profile/`.

4. To close the background server and browser cleanly, click **`Close App`** in the footer.

## Project Files

| File | Purpose |
| --- | --- |
| `server.py` | FastAPI backend, smart Excel parser, Playwright single-window WhatsApp Web controller, and batch queue |
| `index.html` | Single-file, light-mode dashboard UI |
| `launcher.ps1` | Silent background launcher with automatic version restart |
| `run.bat` | One-click Windows entry point |
| `requirements.txt` | Python dependencies |

## Privacy & Git Safety

`.gitignore` excludes all local/private data so it is never committed:
- `*.xlsx` / `*.xls` (customer lists)
- `whatsapp_profile/` (saved WhatsApp Web login session)
- `sent_history.json` (sent history)
- `campaign_media/`, `server.log`, `server_err.log`

## Disclaimer

Use responsibly with customers who expect to hear from you. Keep daily volumes modest with wait timers between messages to stay safe on WhatsApp.
