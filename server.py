"""Surbhi Collection — Fast, seamless text-only WhatsApp Web sender.

Single-file backend combining:
- Smart Excel reader (defaults to WhatsApp_Send_List.xlsx, read-only)
- Safe sent-history tracking (sent_history.json)
- Single-window, two-tab Playwright WhatsApp Web controller:
    Tab 1: This app (http://127.0.0.1:8000)
    Tab 2: WhatsApp Web (reused forever — zero extra tabs)
  Switches chats IN-PLACE via WhatsApp Web's New Chat search so it does NOT
  reload WhatsApp Web on every customer (falls back to direct URL only if
  a number isn't found via search).
"""

from __future__ import annotations

import atexit
import concurrent.futures
import json
import os
import queue
import re
import threading
import time
import urllib.parse
from pathlib import Path
from typing import Callable, List, Optional

import pandas as pd
from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel

try:
    from playwright.sync_api import sync_playwright
    PLAYWRIGHT_AVAILABLE = True
except Exception:
    sync_playwright = None
    PLAYWRIGHT_AVAILABLE = False

APP_VERSION = 7
HELPER_URL = "http://127.0.0.1:8000"

BASE_DIR = Path(__file__).resolve().parent
PREFERRED_EXCEL = BASE_DIR / "WhatsApp_Send_List.xlsx"
BACKUP_EXCEL = BASE_DIR / "Customer_Names_Numbers.xlsx"
HISTORY_FILE = BASE_DIR / "sent_history.json"
PROFILE_DIR = BASE_DIR / "whatsapp_profile"

EXCEL_EXTS = {".xlsx", ".xls"}


# ---------------------------------------------------------------------------
# Helpers: safe files, sent history, Excel parsing
# ---------------------------------------------------------------------------

def resolve_safe_child(parent: Path, filename: str) -> Path:
    safe_name = Path(filename).name
    if not safe_name or safe_name in (".", ".."):
        raise HTTPException(status_code=400, detail="Invalid filename.")
    root = parent.resolve()
    target = (root / safe_name).resolve()
    try:
        target.relative_to(root)
    except ValueError:
        raise HTTPException(status_code=400, detail="Invalid file path.")
    return target


def load_history() -> set[str]:
    if HISTORY_FILE.exists():
        try:
            data = json.loads(HISTORY_FILE.read_text(encoding="utf-8"))
            if isinstance(data, list):
                return {str(p) for p in data if p}
        except Exception:
            return set()
    return set()


def save_history(phones: set[str]):
    tmp = HISTORY_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(sorted(phones), indent=2), encoding="utf-8")
    tmp.replace(HISTORY_FILE)


def normalize_phone(raw_value) -> str:
    if pd.isna(raw_value):
        return ""
    if isinstance(raw_value, int):
        text = str(raw_value)
    elif isinstance(raw_value, float):
        text = str(int(raw_value)) if raw_value.is_integer() else str(raw_value)
    else:
        text = str(raw_value).strip()
        if re.fullmatch(r"\d+\.0+", text):
            text = text.split(".", 1)[0]
    digits = "".join(ch for ch in text if ch.isdigit())
    if len(digits) == 11 and digits.startswith("0"):
        digits = digits[1:]
    if len(digits) == 10:
        return "91" + digits
    if 11 <= len(digits) <= 15:
        return digits
    return ""


def detect_columns(df: pd.DataFrame) -> tuple[Optional[str], Optional[str]]:
    name_col = None
    phone_col = None
    for raw in df.columns:
        low = str(raw).strip().lower()
        if any(k in low for k in ("s.no", "sr.no", "sr no", "serial")):
            continue
        if phone_col is None and any(
            k in low for k in ("phone", "mobile", "whatsapp", "number", "contact", "tel", "mob")
        ):
            phone_col = raw
            continue
        if name_col is None and any(k in low for k in ("name", "customer", "client", "person")):
            name_col = raw
    if name_col is not None and phone_col is not None and name_col != phone_col:
        return name_col, phone_col
    return None, None


def parse_excel(path: Path) -> dict:
    """Read contacts without modifying the Excel file."""
    with pd.ExcelFile(path) as xl:
        sheets = xl.sheet_names
        if not sheets:
            raise ValueError("Excel file has no sheets.")

        default_message = None
        for sname in sheets:
            if sname.strip().lower() == "message":
                msg_df = pd.read_excel(xl, sheet_name=sname, header=None)
                if msg_df.shape[0] >= 2 and msg_df.shape[1] >= 1 and not pd.isna(msg_df.iat[1, 0]):
                    cand = str(msg_df.iat[1, 0]).strip()
                    if cand:
                        default_message = cand

        ordered = sorted(sheets, key=lambda s: (0 if s.strip().lower() == "customers" else 1))
        chosen_sheet = None
        chosen_df = None
        name_col = None
        phone_col = None

        for sname in ordered:
            if sname.strip().lower() == "check these":
                continue
            df = pd.read_excel(xl, sheet_name=sname)
            if df.shape[1] < 2:
                continue
            nc, pc = detect_columns(df)
            if nc is not None and pc is not None:
                chosen_sheet, chosen_df, name_col, phone_col = sname, df, nc, pc
                break

        if chosen_df is None:
            for sname in ordered:
                if sname.strip().lower() == "check these":
                    continue
                df = pd.read_excel(xl, sheet_name=sname)
                if df.shape[1] >= 2:
                    chosen_sheet, chosen_df = sname, df
                    name_col, phone_col = df.columns[0], df.columns[1]
                    break

    if chosen_df is None:
        raise ValueError("Excel must have at least 2 columns: Name and Phone Number.")

    contacts: List[dict] = []
    seen = set()
    skipped_invalid = 0
    skipped_duplicates = 0

    for _, row in chosen_df.iterrows():
        phone = normalize_phone(row[phone_col])
        if not phone:
            if not pd.isna(row[phone_col]) and str(row[phone_col]).strip():
                skipped_invalid += 1
            continue
        if phone in seen:
            skipped_duplicates += 1
            continue
        seen.add(phone)

        raw_name = row[name_col]
        name = "" if pd.isna(raw_name) else str(raw_name).strip()
        if not name or name.lower() == "nan":
            name = "Friend"

        contacts.append({
            "index": len(contacts) + 1,
            "name": name,
            "phone": phone,
            "display_phone": phone[2:] if phone.startswith("91") and len(phone) == 12 else phone,
        })

    return {
        "sheet_name": chosen_sheet,
        "contacts": contacts,
        "skipped_invalid": skipped_invalid,
        "skipped_duplicates": skipped_duplicates,
        "default_message": default_message,
    }


def list_excel_files() -> List[str]:
    return sorted(
        f.name
        for f in BASE_DIR.iterdir()
        if f.is_file() and f.suffix.lower() in EXCEL_EXTS and not f.name.startswith("~$")
    )


def format_message(template: str, name: str) -> str:
    return re.sub(r"\{name\}", lambda _: name, template, flags=re.IGNORECASE)


# ---------------------------------------------------------------------------
# Fast single-window, two-tab Playwright WhatsApp Web controller
# ---------------------------------------------------------------------------

class WhatsAppError(RuntimeError):
    pass


class WhatsAppBrowser:
    def __init__(self, profile_dir: Path, helper_url: str):
        self.profile_dir = profile_dir
        self.helper_url = helper_url.rstrip("/")
        self._tasks: "queue.Queue[tuple[Callable, concurrent.futures.Future]]" = queue.Queue()
        self._thread: Optional[threading.Thread] = None
        self._lock = threading.Lock()

        # Owned solely by worker thread:
        self._pw = None
        self._context = None
        self._helper_page = None
        self._wa_page = None
        self._browser_name: Optional[str] = None
        self._last_phone: Optional[str] = None

        atexit.register(self.shutdown)

    def _ensure_thread(self):
        with self._lock:
            if self._thread is None or not self._thread.is_alive():
                self._thread = threading.Thread(
                    target=self._loop, name="surbhi-wa-browser", daemon=True
                )
                self._thread.start()

    def _loop(self):
        while True:
            fn, fut = self._tasks.get()
            if fut.cancelled():
                continue
            try:
                fut.set_result(fn())
            except Exception as exc:
                fut.set_exception(exc)

    def _call(self, fn: Callable, timeout: float = 75.0):
        if not PLAYWRIGHT_AVAILABLE:
            raise WhatsAppError("Playwright is not installed.")
        self._ensure_thread()
        fut: concurrent.futures.Future = concurrent.futures.Future()
        self._tasks.put((fn, fut))
        return fut.result(timeout=timeout)

    def _open(self, page) -> bool:
        try:
            if page is None or page.is_closed():
                return False
            _ = page.url
            return True
        except Exception:
            return False

    def _alive(self) -> bool:
        try:
            if self._context is None:
                return False
            pages = self._context.pages
            if not pages:
                return False
            _ = pages[0].url
            return True
        except Exception:
            self._cleanup()
            return False

    def _cleanup(self):
        try:
            if self._context is not None:
                self._context.close()
        except Exception:
            pass
        try:
            if self._pw is not None:
                self._pw.stop()
        except Exception:
            pass
        self._context = None
        self._helper_page = None
        self._wa_page = None
        self._pw = None
        self._browser_name = None
        self._last_phone = None

    def _sync_pages(self):
        if not self._alive():
            return
        pages = list(self._context.pages)
        if not self._open(self._helper_page):
            self._helper_page = next(
                (p for p in pages if (p.url or "").startswith(self.helper_url)), None
            )
        if not self._open(self._wa_page):
            self._wa_page = next(
                (p for p in pages if "web.whatsapp.com" in (p.url or "")), None
            )

    def _ensure_context(self):
        if self._alive():
            self._sync_pages()
            return
        self._cleanup()
        self.profile_dir.mkdir(parents=True, exist_ok=True)
        self._pw = sync_playwright().start()

        args = [
            "--no-default-browser-check",
            "--start-maximized",
        ]
        last_exc = None
        for channel, label in (("chrome", "Chrome"), ("msedge", "Edge"), (None, "Chromium")):
            try:
                kw = dict(
                    user_data_dir=str(self.profile_dir),
                    headless=False,
                    args=args,
                    no_viewport=True,
                    chromium_sandbox=True,
                    ignore_default_args=["--enable-automation", "--no-sandbox"],
                )
                if channel:
                    kw["channel"] = channel
                self._context = self._pw.chromium.launch_persistent_context(**kw)
                self._browser_name = label
                break
            except Exception as exc:
                last_exc = exc

        if self._context is None:
            self._cleanup()
            raise WhatsAppError(f"Could not open Chrome or Edge: {last_exc}")

        pages = list(self._context.pages)
        if pages:
            self._helper_page = pages[0]
            for extra in pages[1:]:
                if "web.whatsapp.com" in (extra.url or "") and self._wa_page is None:
                    self._wa_page = extra
                else:
                    try:
                        extra.close()
                    except Exception:
                        pass
        else:
            self._helper_page = self._context.new_page()

    def _ensure_helper_tab(self):
        self._ensure_context()
        if not self._open(self._helper_page):
            blank = next(
                (
                    p for p in self._context.pages
                    if p != self._wa_page
                    and (p.url or "") in ("", "about:blank", "chrome://newtab/", "edge://newtab/")
                ),
                None,
            )
            self._helper_page = blank if blank is not None else self._context.new_page()
        if not (self._helper_page.url or "").startswith(self.helper_url):
            self._helper_page.goto(self.helper_url, wait_until="domcontentloaded")
        return self._helper_page

    def _ensure_wa_tab(self, load_home: bool = False):
        self._ensure_context()
        if not self._open(self._wa_page):
            blank = next(
                (
                    p for p in self._context.pages
                    if p != self._helper_page
                    and (p.url or "") in ("", "about:blank", "chrome://newtab/", "edge://newtab/")
                ),
                None,
            )
            self._wa_page = blank if blank is not None else self._context.new_page()

        for p in list(self._context.pages):
            if p not in (self._helper_page, self._wa_page) and "web.whatsapp.com" in (p.url or ""):
                try:
                    p.close()
                except Exception:
                    pass

        if load_home and not (self._wa_page.url or "").startswith("https://web.whatsapp.com"):
            self._wa_page.goto("https://web.whatsapp.com/", wait_until="domcontentloaded")
        return self._wa_page

    def _login_state(self) -> str:
        if not self._alive():
            return "closed"
        self._sync_pages()
        if not self._open(self._wa_page):
            return "closed"
        p = self._wa_page
        try:
            if not (p.url or "").startswith("https://web.whatsapp.com"):
                return "loading"
            for sel in (
                "#pane-side",
                "[data-testid='chat-list']",
                "[aria-label='Chat list']",
                "[aria-label='New chat']",
                "footer div[contenteditable='true']",
            ):
                if p.locator(sel).count() > 0:
                    return "ready"
            for sel in (
                "canvas[aria-label*='Scan' i]",
                "div[data-ref]",
                "text=Scan the QR code",
                "text=Link with phone number",
            ):
                if p.locator(sel).count() > 0:
                    return "needs_login"
            return "loading"
        except Exception:
            return "loading"

    def _header_text(self, page) -> str:
        try:
            hdr = page.locator("#main header")
            if hdr.count() > 0 and hdr.first.is_visible():
                return (hdr.first.inner_text() or "").strip()
        except Exception:
            pass
        return ""

    def _type_multiline(self, page, locator, text: str):
        if not text:
            return
        locator.click(timeout=4000)
        time.sleep(0.08)
        try:
            page.keyboard.press("Control+A")
            page.keyboard.press("Backspace")
        except Exception:
            pass
        lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
        for i, line in enumerate(lines):
            if line:
                page.keyboard.insert_text(line)
            if i < len(lines) - 1:
                page.keyboard.press("Shift+Enter")
        time.sleep(0.08)

    def _click_send(self, page, compose) -> bool:
        for sel in (
            "footer button[aria-label='Send']",
            "footer div[role='button'][aria-label='Send']",
            "footer span[data-icon='wds-ic-send-filled']",
            "footer span[data-icon='send']",
        ):
            loc = page.locator(sel).last
            try:
                if loc.count() > 0 and loc.is_visible():
                    loc.click(timeout=3000)
                    time.sleep(0.25)
                    return True
            except Exception:
                continue
        try:
            compose.press("Enter")
            time.sleep(0.25)
            return True
        except Exception:
            return False

    def _switch_chat_without_reload(self, page, phone: str) -> Optional[object]:
        """Instant in-app chat switch via WhatsApp Web's New Chat search (ZERO reload!).

        Returns the active compose box locator if switched successfully, else None.
        """
        if self._login_state() != "ready":
            return None

        # If we literally just opened this exact phone number, reuse it immediately
        if self._last_phone == phone:
            compose = page.locator("footer div[contenteditable='true'], div[contenteditable='true'][data-tab='10']")
            if compose.count() > 0 and compose.first.is_visible():
                return compose.first

        prev_header = self._header_text(page)
        ten_digit = phone[2:] if phone.startswith("91") and len(phone) == 12 else phone
        queries = [f"+{phone}", ten_digit] if ten_digit != phone else [f"+{phone}"]

        # Open New Chat drawer
        opened_drawer = False
        for sel in (
            "button[aria-label='New chat']",
            "div[role='button'][aria-label='New chat']",
            "[title='New chat']",
            "span[data-icon='new-chat-outline']",
            "span[data-icon='chat']",
        ):
            btn = page.locator(sel).first
            try:
                if btn.count() > 0 and btn.is_visible():
                    btn.click(timeout=2500)
                    opened_drawer = True
                    break
            except Exception:
                continue

        if not opened_drawer:
            return None

        time.sleep(0.2)

        # Find the search input inside the New Chat drawer (not inside #main/footer)
        search_box = None
        for sel in (
            "div[contenteditable='true'][aria-label*='Search name or number' i]",
            "div[contenteditable='true'][aria-label*='Search' i]",
            "div[contenteditable='true'][data-tab='3']",
        ):
            locs = page.locator(sel)
            for idx in range(locs.count()):
                loc = locs.nth(idx)
                try:
                    if loc.is_visible():
                        search_box = loc
                        break
                except Exception:
                    continue
            if search_box is not None:
                break

        if search_box is None:
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
            return None

        # Try "+91XXXXXXXXXX" first (works for unsaved numbers!), then 10-digit (saved)
        for q in queries:
            try:
                search_box.click(timeout=2500)
                page.keyboard.press("Control+A")
                page.keyboard.press("Backspace")
                page.keyboard.insert_text(q)
            except Exception:
                continue

            # Wait up to ~2.8s for WhatsApp Web to show a clickable contact row
            deadline = time.time() + 2.8
            matched_and_clicked = False
            while time.time() < deadline:
                # Check if "No results found" settled quickly
                no_res = page.locator("text=No results found")
                if no_res.count() > 0 and no_res.first.is_visible():
                    break

                # Look for a clickable chat row in the New Chat drawer
                clicked = page.evaluate(
                    """(phoneDigits) => {
                      const ten = phoneDigits.length === 12 && phoneDigits.startsWith('91')
                        ? phoneDigits.slice(2) : phoneDigits;
                      const rows = Array.from(document.querySelectorAll('[role="listitem"], [role="button"], [data-testid="cell-frame-container"]'));
                      // Filter to elements inside the left side drawer (x < 520px, not top header)
                      for (const el of rows) {
                        const r = el.getBoundingClientRect();
                        if (r.width < 160 || r.height < 40 || r.height > 120 || r.left > 480 || r.top < 110) continue;
                        const txt = (el.innerText || '').replace(/\\s+/g, ' ').trim();
                        if (!txt || /no results|looking for chats|new group|new community|new contact|frequently contacted/i.test(txt)) continue;
                        const digits = txt.replace(/\\D/g, '');
                        if (digits.includes(ten) || digits.includes(phoneDigits)) {
                          el.click();
                          return true;
                        }
                      }
                      return false;
                    }""",
                    phone,
                )
                if clicked:
                    matched_and_clicked = True
                    break

                # Fallback check: if Enter is accepted once "Not in your contacts" / single row appears
                time.sleep(0.22)

            if not matched_and_clicked:
                continue

            # Wait briefly for #main chat header to switch to the new chat
            chat_deadline = time.time() + 2.5
            while time.time() < chat_deadline:
                compose = page.locator("footer div[contenteditable='true'], div[contenteditable='true'][data-tab='10']")
                if compose.count() > 0 and compose.first.is_visible():
                    cur_header = self._header_text(page)
                    if cur_header and (cur_header != prev_header or self._last_phone == phone):
                        self._last_phone = phone
                        return compose.first
                time.sleep(0.15)

        # Close drawer cleanly before falling back to direct URL
        try:
            page.keyboard.press("Escape")
        except Exception:
            pass
        return None

    def _wait_chat_after_goto(self, page, timeout_sec: float = 45.0):
        deadline = time.time() + timeout_sec
        compose_sel = "footer div[contenteditable='true'], div[contenteditable='true'][data-tab='10']"
        while time.time() < deadline:
            if page.is_closed():
                raise WhatsAppError("WhatsApp Web tab was closed.")
            for sel in (
                "text=Phone number shared via url is invalid",
                "text=isn't on WhatsApp",
                "text=is not on WhatsApp",
            ):
                loc = page.locator(sel)
                if loc.count() > 0 and loc.first.is_visible():
                    try:
                        ok = page.locator("button:has-text('OK'), div[role='button']:has-text('OK')").first
                        if ok.count() > 0:
                            ok.click(timeout=1500)
                    except Exception:
                        pass
                    raise WhatsAppError("This phone number is not on WhatsApp.")

            compose = page.locator(compose_sel)
            if compose.count() > 0 and compose.first.is_visible():
                return compose.first

            for sel in ("canvas[aria-label*='Scan' i]", "div[data-ref]", "text=Scan the QR code"):
                loc = page.locator(sel)
                if loc.count() > 0 and loc.first.is_visible():
                    raise WhatsAppError("Please scan the QR code in the WhatsApp Web tab first.")

            time.sleep(0.35)

        raise WhatsAppError("WhatsApp Web took too long to open this chat. Please try again.")

    # Public API
    def status(self) -> dict:
        if not PLAYWRIGHT_AVAILABLE:
            return {"installed": False, "state": "not_installed", "browser": None}
        try:
            def _check():
                return {
                    "installed": True,
                    "state": self._login_state(),
                    "browser": self._browser_name,
                }
            return self._call(_check, timeout=15.0)
        except Exception:
            return {"installed": True, "state": "closed", "browser": None}

    def launch(self, open_wa: bool = False) -> dict:
        def _go():
            helper = self._ensure_helper_tab()
            if open_wa:
                wa = self._ensure_wa_tab(load_home=True)
                try:
                    wa.bring_to_front()
                except Exception:
                    pass
            else:
                try:
                    helper.bring_to_front()
                except Exception:
                    pass
            time.sleep(0.25)
            return {"ok": True, "state": self._login_state(), "browser": self._browser_name}
        return self._call(_go, timeout=45.0)

    def _install_watcher_on_thread(self, page):
        """Inject lightweight Enter / Send-button watcher & reset flags."""
        page.evaluate(
            """() => {
              window.__surbhiSent = false;
              window.__surbhiSkip = false;
              window.__surbhiStop = false;
              window.__surbhiSawText = false;
              if (!window.__surbhiListenerInstalled) {
                window.__surbhiListenerInstalled = true;
                document.addEventListener('keydown', (e) => {
                  if (e.key !== 'Enter' || e.shiftKey || e.ctrlKey || e.metaKey || e.altKey) return;
                  const t = e.target;
                  if (!t || !t.closest || !t.closest('div[contenteditable="true"]')) return;
                  // Ignore search box (inside #side / #pane-side)
                  if (t.closest('#pane-side') || t.closest('#side')) return;
                  const txt = (t.innerText || '').trim();
                  const hasOverlay = !!document.querySelector('[aria-label*="caption" i], [data-icon="wds-ic-send-filled"]');
                  if (txt.length > 0 || hasOverlay) {
                    window.__surbhiSent = true;
                  }
                }, true);
                document.addEventListener('click', (e) => {
                  const t = e.target;
                  if (!t || !t.closest) return;
                  const sendBtn = t.closest('button[aria-label="Send"], div[role="button"][aria-label="Send"], span[data-icon="send"], span[data-icon="wds-ic-send-filled"]');
                  if (sendBtn && !sendBtn.closest('#surbhi-wa-pill')) {
                    window.__surbhiSent = true;
                  }
                }, true);
              }
            }"""
        )

    def _show_pill_on_thread(self, page, text: str, tone: str = "sage", show_skip: bool = False, skip_label: str = "Skip", show_stop: bool = True, auto_hide_ms: int = 0):
        page.evaluate(
            """([text, tone, showSkip, skipLabel, showStop, autoHideMs]) => {
              let wrap = document.getElementById('surbhi-wa-pill');
              if (!wrap) {
                wrap = document.createElement('div');
                wrap.id = 'surbhi-wa-pill';
                wrap.style.cssText = 'position:fixed;top:12px;left:50%;transform:translateX(-50%);z-index:2147483647;pointer-events:none;font-family:"Segoe UI",system-ui,sans-serif;';
                document.body.appendChild(wrap);
              }
              const bg = tone === 'amber' ? '#fef7e6' : '#fffdf9';
              const bd = tone === 'amber' ? '#eed7a1' : '#c4e1cf';
              const fg = tone === 'amber' ? '#8b5c1a' : '#2c6d4c';
              wrap.innerHTML = '';
              const pill = document.createElement('div');
              pill.style.cssText = `pointer-events:auto;display:flex;align-items:center;gap:10px;background:${bg};border:1.5px solid ${bd};color:${fg};padding:8px 14px;border-radius:999px;box-shadow:0 8px 24px rgba(80,70,55,0.16);font-size:13.5px;font-weight:600;white-space:nowrap;`;
              const span = document.createElement('span');
              span.textContent = text;
              pill.appendChild(span);
              if (showSkip) {
                const sb = document.createElement('button');
                sb.type = 'button';
                sb.textContent = skipLabel;
                sb.style.cssText = 'border:1px solid #c4e1cf;background:#eaf5ee;color:#2c6d4c;border-radius:999px;padding:4px 10px;font-size:12px;font-weight:700;cursor:pointer;';
                sb.onclick = () => { window.__surbhiSkip = true; };
                pill.appendChild(sb);
              }
              if (showStop) {
                const xb = document.createElement('button');
                xb.type = 'button';
                xb.textContent = 'Stop';
                xb.style.cssText = 'border:1px solid #e9c9c9;background:#fdf1f1;color:#9e4747;border-radius:999px;padding:4px 10px;font-size:12px;font-weight:700;cursor:pointer;';
                xb.onclick = () => { window.__surbhiStop = true; };
                pill.appendChild(xb);
              }
              wrap.appendChild(pill);
              if (window.__surbhiHideTimer) clearTimeout(window.__surbhiHideTimer);
              if (autoHideMs > 0) {
                window.__surbhiHideTimer = setTimeout(() => {
                  const el = document.getElementById('surbhi-wa-pill');
                  if (el) el.remove();
                }, autoHideMs);
              }
            }""",
            [text, tone, show_skip, skip_label, show_stop, auto_hide_ms],
        )

    def _hide_pill_on_thread(self, page):
        try:
            page.evaluate("() => { const el = document.getElementById('surbhi-wa-pill'); if (el) el.remove(); }")
        except Exception:
            pass

    def show_pill(self, text: str, tone: str = "sage", show_skip: bool = False, skip_label: str = "Skip", show_stop: bool = True, auto_hide_ms: int = 0):
        def _go():
            if not self._open(self._wa_page):
                return
            self._show_pill_on_thread(self._wa_page, text, tone, show_skip, skip_label, show_stop, auto_hide_ms)
        try:
            self._call(_go, timeout=8.0)
        except Exception:
            pass

    def hide_pill(self):
        def _go():
            if not self._open(self._wa_page):
                return
            self._hide_pill_on_thread(self._wa_page)
        try:
            self._call(_go, timeout=6.0)
        except Exception:
            pass

    def poll_watch(self) -> dict:
        def _go():
            if not self._open(self._wa_page):
                return {"closed": True, "sent": False, "skip": False, "stop": True, "empty": False}
            return self._wa_page.evaluate(
                """() => {
                  const box = document.querySelector('footer div[contenteditable="true"], div[contenteditable="true"][data-tab="10"]');
                  const txt = box ? (box.innerText || '').trim() : '';
                  if (txt.length > 0) window.__surbhiSawText = true;
                  return {
                    closed: false,
                    sent: !!window.__surbhiSent,
                    skip: !!window.__surbhiSkip,
                    stop: !!window.__surbhiStop,
                    saw_text: !!window.__surbhiSawText,
                    empty: !!(box && txt.length === 0),
                  };
                }"""
            )
        return self._call(_go, timeout=8.0)

    def send(self, phone: str, message: str, auto_send: bool = False, focus: bool = True, arm_watcher: bool = False, pill_text: str = "") -> dict:
        def _go():
            self._ensure_helper_tab()
            page = self._ensure_wa_tab(load_home=True)
            if focus:
                try:
                    page.bring_to_front()
                except Exception:
                    pass

            # Fast path: switch chat IN-PLACE with ZERO page reload!
            instant = False
            compose = self._switch_chat_without_reload(page, phone)
            if compose is not None:
                instant = True
                if message.strip():
                    self._type_multiline(page, compose, message)
            else:
                # Fallback path: direct URL navigation (still in the exact same Tab 2)
                encoded = urllib.parse.quote(message, safe="")
                page.goto(f"https://web.whatsapp.com/send?phone={phone}&text={encoded}", wait_until="domcontentloaded")
                compose = self._wait_chat_after_goto(page)
                self._last_phone = phone
                try:
                    existing = (compose.inner_text() or "").strip()
                except Exception:
                    existing = ""
                if not existing and message.strip():
                    self._type_multiline(page, compose, message)

            auto_sent = False
            if auto_send:
                auto_sent = self._click_send(page, compose)
            elif arm_watcher:
                # Keep cursor right inside the compose box so Dad just presses Enter!
                try:
                    compose.focus()
                except Exception:
                    pass
                self._install_watcher_on_thread(page)
                if pill_text:
                    self._show_pill_on_thread(page, pill_text, "sage", True, "Skip →", True, 0)

            return {
                "ok": True,
                "instant": instant,
                "auto_sent": auto_sent,
            }

        return self._call(_go, timeout=85.0)

    def shutdown(self):
        if self._context is None and self._pw is None:
            return
        if self._thread is None or not self._thread.is_alive():
            return
        try:
            self._call(self._cleanup, timeout=10.0)
        except Exception:
            pass


# ---------------------------------------------------------------------------
# Hands-free Batch Runner (works for BOTH Auto-Send ON and manual Enter mode!)
# ---------------------------------------------------------------------------

class BatchRunner:
    def __init__(self, browser: WhatsAppBrowser):
        self.browser = browser
        self._lock = threading.Lock()
        self._stop_evt = threading.Event()
        self._skip_evt = threading.Event()
        self._thread: Optional[threading.Thread] = None
        self._state = {
            "running": False,
            "phase": "idle",
            "index": 0,
            "total": 0,
            "current_name": "",
            "current_phone": "",
            "countdown": 0,
            "auto_send": False,
            "sent_count": 0,
            "skipped_count": 0,
            "last_message": "",
            "error": "",
        }

    def status(self) -> dict:
        with self._lock:
            return dict(self._state)

    def stop(self):
        self._stop_evt.set()
        self._skip_evt.set()
        self.browser.hide_pill()

    def skip(self):
        self._skip_evt.set()

    def _update(self, **kw):
        with self._lock:
            self._state.update(kw)

    def start(self, contacts: List[dict], message_template: str, wait_sec: int, auto_send: bool):
        if not PLAYWRIGHT_AVAILABLE:
            raise WhatsAppError("Playwright is not installed.")
        if not contacts:
            raise WhatsAppError("Please select at least 1 customer.")

        # Stop any previous run cleanly
        if self._thread is not None and self._thread.is_alive():
            self._stop_evt.set()
            self._skip_evt.set()
            self._thread.join(timeout=3.0)

        self._stop_evt.clear()
        self._skip_evt.clear()
        self._update(
            running=True,
            phase="opening",
            index=0,
            total=len(contacts),
            current_name=contacts[0]["name"],
            current_phone=contacts[0]["phone"],
            countdown=0,
            auto_send=auto_send,
            sent_count=0,
            skipped_count=0,
            last_message="Starting batch…",
            error="",
        )

        self._thread = threading.Thread(
            target=self._run,
            args=(contacts, message_template, max(1, min(120, wait_sec)), auto_send),
            name="surbhi-batch-runner",
            daemon=True,
        )
        self._thread.start()

    def _run(self, contacts: List[dict], template: str, wait_sec: int, auto_send: bool):
        sent_ok = 0
        skipped = 0
        total = len(contacts)

        try:
            for i, c in enumerate(contacts):
                if self._stop_evt.is_set():
                    self._update(running=False, phase="stopped", countdown=0, last_message=f"Stopped at {i}/{total}.")
                    self.browser.show_pill(f"Stopped ({sent_ok} sent)", "amber", False, "", False, 2500)
                    return

                self._skip_evt.clear()
                phone = "".join(ch for ch in str(c.get("phone", "")) if ch.isdigit())
                name = str(c.get("name", "Friend")).strip() or "Friend"
                msg = format_message(template, name)

                self._update(
                    phase="opening",
                    index=i + 1,
                    current_name=name,
                    current_phone=phone,
                    countdown=0,
                    last_message=f"Opening {name} ({i + 1}/{total})…",
                )

                try:
                    pill_text = f"{i + 1}/{total} • {name} — Press Enter to send"
                    res = self.browser.send(
                        phone=phone,
                        message=msg,
                        auto_send=auto_send,
                        focus=(i == 0),
                        arm_watcher=(not auto_send),
                        pill_text=pill_text,
                    )
                except WhatsAppError as exc:
                    skipped += 1
                    self._update(skipped_count=skipped, last_message=f"Skipped {name}: {exc}")
                    self.browser.show_pill(f"Skipped {name} (not on WhatsApp)", "amber", False, "", True, 0)
                    # Brief pause so user notices the skip
                    for _ in range(6):
                        if self._stop_evt.is_set():
                            break
                        time.sleep(0.25)
                    continue

                if auto_send:
                    was_sent = bool(res.get("auto_sent"))
                    if was_sent:
                        sent = load_history()
                        sent.add(phone)
                        save_history(sent)
                        sent_ok += 1
                        speed = " (instant)" if res.get("instant") else ""
                        self._update(sent_count=sent_ok, last_message=f"Sent to {name} ({i + 1}/{total}){speed}")
                    else:
                        skipped += 1
                        self._update(skipped_count=skipped, last_message=f"Could not auto-send to {name}.")
                else:
                    # Wait inside Tab 2 until Dad presses Enter / clicks Send (NO switching back to Tab 1!)
                    self._update(
                        phase="waiting_send",
                        last_message=f"{name} ready in Tab 2 — press Enter or click Send arrow",
                    )
                    empty_since = None
                    was_sent = False
                    was_skipped = False

                    while not self._stop_evt.is_set():
                        if self._skip_evt.is_set():
                            was_skipped = True
                            break
                        try:
                            st = self.browser.poll_watch()
                        except Exception:
                            st = {"closed": True, "stop": True}

                        if st.get("closed") or st.get("stop"):
                            self._stop_evt.set()
                            break
                        if st.get("skip"):
                            was_skipped = True
                            break
                        if st.get("sent"):
                            was_sent = True
                            break
                        # Secondary safety check: box had text, then cleared for >= 0.7s
                        if st.get("saw_text") and st.get("empty"):
                            if empty_since is None:
                                empty_since = time.time()
                            elif time.time() - empty_since >= 0.7:
                                was_sent = True
                                break
                        else:
                            empty_since = None

                        time.sleep(0.25)

                    if self._stop_evt.is_set():
                        self._update(running=False, phase="stopped", countdown=0, last_message=f"Stopped ({sent_ok} sent).")
                        self.browser.show_pill(f"Stopped ({sent_ok} sent)", "amber", False, "", False, 2500)
                        return

                    if was_sent:
                        sent = load_history()
                        sent.add(phone)
                        save_history(sent)
                        sent_ok += 1
                        self._update(sent_count=sent_ok, last_message=f"Sent to {name} ({i + 1}/{total})")
                    elif was_skipped:
                        skipped += 1
                        self._update(skipped_count=skipped, last_message=f"Skipped {name}")

                # Countdown before opening the next customer (if any left)
                if i < total - 1 and not self._stop_evt.is_set():
                    next_name = str(contacts[i + 1].get("name", "Next")).strip()
                    self._skip_evt.clear()
                    deadline = time.time() + wait_sec
                    last_shown = -1

                    while not self._stop_evt.is_set() and not self._skip_evt.is_set():
                        left = max(0, int((deadline - time.time()) + 0.99))
                        if left <= 0:
                            break
                        if left != last_shown:
                            last_shown = left
                            self._update(phase="countdown", countdown=left)
                            prefix = "Sent ✓" if (auto_send or was_sent) else "Skipped"
                            self.browser.show_pill(
                                f"{prefix} • Next ({next_name}) in {left}s…",
                                "sage",
                                True,
                                "Next Now",
                                True,
                                0,
                            )
                        # Check pill buttons in Tab 2
                        try:
                            st = self.browser.poll_watch()
                            if st.get("closed") or st.get("stop"):
                                self._stop_evt.set()
                                break
                            if st.get("skip"):
                                break
                        except Exception:
                            self._stop_evt.set()
                            break
                        time.sleep(0.25)

            if self._stop_evt.is_set():
                self._update(running=False, phase="stopped", countdown=0, last_message=f"Stopped ({sent_ok} sent).")
                self.browser.show_pill(f"Stopped ({sent_ok} sent)", "amber", False, "", False, 2500)
            else:
                self._update(
                    running=False,
                    phase="done",
                    countdown=0,
                    last_message=f"All done! Sent {sent_ok} of {total}" + (f" ({skipped} skipped)." if skipped else "."),
                )
                self.browser.show_pill(f"All done! ({sent_ok}/{total} sent)", "sage", False, "", False, 4000)
        except Exception as exc:
            self._update(running=False, phase="error", countdown=0, error=str(exc), last_message=f"Stopped: {exc}")
            self.browser.show_pill("Stopped — check app tab", "amber", False, "", False, 4000)


# ---------------------------------------------------------------------------
# FastAPI app & routes
# ---------------------------------------------------------------------------

wa = WhatsAppBrowser(PROFILE_DIR, HELPER_URL)
batch = BatchRunner(wa)

app = FastAPI(title="Surbhi Collection WhatsApp")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)


class PhonePayload(BaseModel):
    phone: str


class SendPayload(BaseModel):
    phone: str
    name: str
    message_template: str
    auto_send: bool = False


class BatchStartPayload(BaseModel):
    contacts: List[dict]
    message_template: str
    wait_sec: int = 6
    auto_send: bool = False


@app.get("/")
def home():
    return FileResponse(BASE_DIR / "index.html")


@app.get("/api/health")
def health():
    return {"ok": True, "version": APP_VERSION, "playwright": PLAYWRIGHT_AVAILABLE}


@app.post("/api/launch")
def launch(open_wa: bool = False):
    if not PLAYWRIGHT_AVAILABLE:
        return {"ok": False, "playwright": False, "url": HELPER_URL}
    try:
        return {"ok": True, "playwright": True, **wa.launch(open_wa=open_wa)}
    except WhatsAppError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Could not open browser: {exc}")


@app.get("/api/web-status")
def web_status():
    return wa.status()


@app.post("/api/web-open")
def web_open():
    try:
        return wa.launch(open_wa=True)
    except WhatsAppError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Could not open WhatsApp Web: {exc}")


@app.post("/api/batch-start")
def batch_start(payload: BatchStartPayload):
    try:
        batch.start(
            contacts=payload.contacts,
            message_template=payload.message_template,
            wait_sec=payload.wait_sec,
            auto_send=payload.auto_send,
        )
        return {"ok": True, **batch.status()}
    except WhatsAppError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.get("/api/batch-status")
def batch_status():
    return batch.status()


@app.post("/api/batch-stop")
def batch_stop():
    batch.stop()
    return {"ok": True, **batch.status()}


@app.post("/api/batch-skip")
def batch_skip():
    batch.skip()
    return {"ok": True}


@app.post("/api/send")
def send_chat(payload: SendPayload):
    digits = "".join(ch for ch in payload.phone if ch.isdigit())
    if len(digits) < 10 or len(digits) > 15:
        raise HTTPException(status_code=400, detail=f"Invalid phone number: {payload.phone}")

    msg = format_message(payload.message_template, payload.name)

    if PLAYWRIGHT_AVAILABLE:
        try:
            res = wa.send(phone=digits, message=msg, auto_send=payload.auto_send)
            return {**res, "mode": "single_tab"}
        except WhatsAppError as exc:
            raise HTTPException(status_code=400, detail=str(exc))
        except Exception as exc:
            raise HTTPException(status_code=500, detail=f"WhatsApp Web error: {exc}")

    encoded = urllib.parse.quote(msg, safe="")
    return {
        "ok": True,
        "mode": "url",
        "url": f"https://web.whatsapp.com/send?phone={digits}&text={encoded}",
        "instant": False,
        "auto_sent": False,
    }


@app.get("/api/state")
def get_state(excel_name: Optional[str] = None):
    available = list_excel_files()
    if excel_name:
        target = resolve_safe_child(BASE_DIR, excel_name)
    elif PREFERRED_EXCEL.exists():
        target = PREFERRED_EXCEL
    elif BACKUP_EXCEL.exists():
        target = BACKUP_EXCEL
    elif available:
        target = BASE_DIR / available[0]
    else:
        raise HTTPException(status_code=404, detail="No Excel file found.")

    if not target.exists():
        raise HTTPException(status_code=404, detail=f"Excel file not found: {target.name}")

    try:
        parsed = parse_excel(target)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Could not read {target.name}: {exc}")

    sent = load_history()
    contacts = parsed["contacts"]
    for c in contacts:
        c["sent"] = c["phone"] in sent

    return {
        "excel_file": target.name,
        "excel_files": available,
        "sheet_name": parsed["sheet_name"],
        "contacts": contacts,
        "sent_count": sum(1 for c in contacts if c["sent"]),
        "skipped_invalid": parsed["skipped_invalid"],
        "skipped_duplicates": parsed["skipped_duplicates"],
        "default_message": parsed["default_message"],
        "playwright": PLAYWRIGHT_AVAILABLE,
    }


@app.post("/api/mark-sent")
def mark_sent(payload: PhonePayload):
    sent = load_history()
    sent.add(payload.phone)
    save_history(sent)
    return {"ok": True}


@app.post("/api/unmark-sent")
def unmark_sent(payload: PhonePayload):
    sent = load_history()
    sent.discard(payload.phone)
    save_history(sent)
    return {"ok": True}


@app.post("/api/reset-history")
def reset_history():
    save_history(set())
    return {"ok": True}


@app.post("/api/shutdown")
def shutdown_server():
    def _stop():
        time.sleep(0.3)
        try:
            batch.stop()
            wa.shutdown()
        except Exception:
            pass
        os._exit(0)

    threading.Thread(target=_stop, daemon=True).start()
    return {"ok": True}
