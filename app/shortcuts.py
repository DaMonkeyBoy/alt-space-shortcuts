"""
Alt+Space Shortcuts
===================
A tiny Windows helper. Press Alt+Space anywhere, type a short code you made
up (like "yt"), press Enter, and the website, file or folder you linked to it
opens.

Everything is managed from inside the app: type "edit" in the box, or
right-click the tray icon and choose "Manage shortcuts". Nobody has to edit a
file by hand. Shortcuts are saved to:

    %APPDATA%\\Alt Space Shortcuts\\shortcuts.json
"""

from __future__ import annotations

import difflib
import json
import os
import queue
import re
import sys
import threading
import time
import webbrowser
from dataclasses import asdict, dataclass
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlsplit, urlunsplit

APP_NAME = "Alt Space Shortcuts"
VERSION = "1.2.3"
IS_WINDOWS = sys.platform == "win32"
MAX_RESULTS = 7

COMMANDS = {
    "edit": "Add, change or delete shortcuts",
    "help": "How to use Alt Space Shortcuts",
    "quit": "Turn Alt Space Shortcuts off",
}

EXAMPLES = [
    {"code": "g", "name": "Google", "links": ["https://www.google.com"]},
    {"code": "yt", "name": "YouTube", "links": ["https://www.youtube.com"]},
    {"code": "gm", "name": "Gmail", "links": ["https://mail.google.com"]},
    {"code": "map", "name": "Google Maps", "links": ["https://maps.google.com"]},
    {"code": "wx", "name": "Weather", "links": ["https://weather.com"]},
    {"code": "dl", "name": "My Downloads folder", "links": ["~/Downloads"]},
    {"code": "news", "name": "Morning news",
     "links": ["https://www.bbc.com/news", "https://apnews.com", "https://www.reuters.com"]},
]


# ---------------------------------------------------------------- where things are saved
def data_dir() -> Path:
    base = os.environ.get("APPDATA") if IS_WINDOWS else None
    base = Path(base) if base else Path.home() / ".config"
    return base / APP_NAME


def shortcuts_file() -> Path:
    return data_dir() / "shortcuts.json"


def log(msg: str) -> None:
    try:
        data_dir().mkdir(parents=True, exist_ok=True)
        with open(data_dir() / "log.txt", "a", encoding="utf-8") as fh:
            fh.write(time.strftime("%Y-%m-%d %H:%M:%S  ") + msg + "\n")
    except OSError:
        pass


# ---------------------------------------------------------------- shortcuts
@dataclass
class Shortcut:
    code: str      # what you type, e.g. "yt"
    name: str      # a friendly name, e.g. "YouTube"
    links: list[str]   # web addresses, files or folders; all open together
    uses: int = 0      # how often it was opened (ties go to the one you use most)
    desktop_app: bool = False   # open online Excel/Word/PowerPoint files in the desktop app

    def kind(self) -> str:
        return "many" if len(self.links) > 1 else link_kind(self.links[0])

    def describe(self) -> str:
        if len(self.links) == 1:
            text = pretty_link(self.links[0])
        else:
            text = f"{len(self.links)} tabs: " + ", ".join(pretty_link(l) for l in self.links)
        if self.desktop_app and any(office_app(l) for l in self.links):
            text = "[opens in desktop app]  " + text
        return text


def split_links(text: str) -> list[str]:
    """One link per line (blank lines ignored)."""
    return [line.strip().strip('"') for line in text.splitlines() if line.strip().strip('"')]


def link_kind(link: str) -> str:
    """'web', 'folder' or 'file', guessed from what the link looks like."""
    low = link.strip().lower()
    if low.startswith("www.") or (_has_scheme(low)):
        return "web"
    path = expand(link)
    if os.path.isdir(path):
        return "folder"
    if os.path.isfile(path):
        return "file"
    if ":\\" in link or link.startswith(("\\\\", "~", "/")):
        return "folder" if not os.path.splitext(link)[1] else "file"
    return "web"           # "youtube.com" etc.


def expand(path: str) -> str:
    return os.path.expandvars(os.path.expanduser(path.strip().strip('"')))


def _has_scheme(link: str) -> bool:
    """True for "https:...", "mailto:...", "ms-excel:..." but not "C:\\folder"."""
    return bool(re.match(r"^[a-z][a-z0-9+.-]+:", link, re.I))


def clean_link(link: str) -> str:
    """Make a typed link usable: add https:// to bare web addresses."""
    link = link.strip().strip('"')
    if link_kind(link) == "web" and not _has_scheme(link):
        link = "https://" + link
    return link


# ---------------------------------------------------------------- Office files online
OFFICE_TYPES = {
    "ms-excel": (".xlsx", ".xlsm", ".xlsb", ".xls", ".csv"),
    "ms-word": (".docx", ".docm", ".doc"),
    "ms-powerpoint": (".pptx", ".pptm", ".ppt"),
}
SHARE_MARKS = {":x:": "ms-excel", ":w:": "ms-word", ":p:": "ms-powerpoint"}


def office_app(link: str) -> str | None:
    """'ms-excel', 'ms-word' or 'ms-powerpoint' if this web link is an Office file."""
    if not link.lower().startswith(("http://", "https://")):
        return None
    parts = urlsplit(link)
    path = unquote(parts.path).lower()
    named = parse_qs(parts.query).get("file", [""])[0].lower()
    for app, exts in OFFICE_TYPES.items():
        if path.endswith(exts) or named.endswith(exts):
            return app
    for mark, app in SHARE_MARKS.items():      # sharing links: /:x:/... = Excel
        if f"/{mark}/" in path:
            return app
    if "doc.aspx" in path or "doc2.aspx" in path or "/_layouts/" in path or "wopiframe" in path:
        return "ms-excel"       # an Office file whose type the link doesn't say: most are Excel
    return None


def _is_cloud_host(host: str) -> bool:
    host = host.lower().split(":")[0]
    return (host.endswith(("sharepoint.com", "sharepoint.us", "sharepoint-df.com",
                           "onedrive.live.com", "officeapps.live.com", "1drv.ms"))
            or ".sharepoint." in host)


def is_cloud_office(link: str) -> bool:
    """A SharePoint or OneDrive Excel/Word/PowerPoint file."""
    # Companies often use their own web address for SharePoint, so the link's
    # shape counts as much as its address.
    if not office_app(link):
        return False
    path = urlsplit(link).path.lower()
    return (_is_cloud_host(urlsplit(link).netloc) or "/_layouts/" in path
            or any(f"/{m}/" in path for m in SHARE_MARKS))


def desktop_link(link: str, force: bool = False) -> str:
    """The same file as a link that opens it in desktop Excel/Word/PowerPoint
    (straight from SharePoint/OneDrive; nothing has to be on the computer).
    force: convert any web link, even one whose shape we don't recognise."""
    app = office_app(link)
    if not app and force and link.lower().startswith(("http://", "https://")):
        return f"ms-excel:ofe|u|{link}"
    if not app:
        return link
    parts = urlsplit(link)
    path = parts.path
    m = re.match(r"^/:[a-z]:/r(/.+)$", path, re.I)       # /:x:/r/sites/...file.xlsx
    if m and "/_layouts/" not in m.group(1).lower():
        path = m.group(1)
    if unquote(path).lower().endswith(OFFICE_TYPES[app]):
        # a real file address: drop "?web=1" and friends, which force the browser
        link = urlunsplit((parts.scheme, parts.netloc, path, "", ""))
    return f"{app}:ofe|u|{link}"


def clean_code(code: str) -> str:
    return " ".join(code.lower().split())


class Store:
    """The list of shortcuts, saved as JSON after every change."""

    def __init__(self, path: Path | None = None) -> None:
        self.path = path or shortcuts_file()
        self.items: list[Shortcut] = []
        self.settings: dict = {}
        self.load()

    def load(self) -> None:
        if not self.path.exists():
            self.items = [Shortcut(**e) for e in EXAMPLES]
            self.settings = {"first_run": True}
            self.save()
            return
        try:
            data = json.loads(self.path.read_text(encoding="utf-8"))
        except (OSError, ValueError) as exc:
            # Keep the broken file so nothing is lost, and start fresh.
            log(f"Could not read {self.path}: {exc}")
            backup = self.path.with_suffix(f".broken-{int(time.time())}.json")
            try:
                self.path.rename(backup)
            except OSError:
                pass
            data = {}
        self.items = []
        for raw in data.get("shortcuts", []):
            try:
                links = raw.get("links") or [raw["link"]]     # "link" = older files
                if isinstance(links, str):
                    links = split_links(links)
                links = [str(l) for l in links if str(l).strip()]
                if not links:
                    continue
                self.items.append(Shortcut(
                    code=clean_code(str(raw["code"])), name=str(raw.get("name") or raw["code"]),
                    links=links, uses=int(raw.get("uses", 0)),
                    desktop_app=bool(raw.get("desktop_app", False))))
            except (KeyError, TypeError, ValueError):
                continue
        self.settings = data.get("settings", {})

    def save(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        tmp = self.path.with_suffix(".tmp")
        data = {"version": 1, "settings": self.settings,
                "shortcuts": [asdict(s) for s in sorted(self.items, key=lambda s: s.code)]}
        tmp.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp, self.path)

    def find(self, code: str) -> Shortcut | None:
        code = clean_code(code)
        return next((s for s in self.items if s.code == code), None)

    def problem(self, code: str, name: str, links: str, editing: Shortcut | None = None) -> str:
        """A plain-language reason a new/changed shortcut can't be saved, or ''."""
        code = clean_code(code)
        if not code:
            return "Please type a shortcut code, like  yt"
        if code in COMMANDS:
            return f'"{code}" is a built-in word. Please pick another code.'
        other = self.find(code)
        if other and other is not editing:
            return f'"{code}" is already used for {other.name}. Please pick another code.'
        if not split_links(links):
            return "Please paste a web address, or pick a file or folder."
        return ""

    def upsert(self, code: str, name: str, links: str, editing: Shortcut | None = None,
               desktop_app: bool = False) -> Shortcut:
        """links: the text from the Opens box, one link per line."""
        code = clean_code(code)
        cleaned = [clean_link(l) for l in split_links(links)]
        name = name.strip() or code
        if editing:
            editing.code, editing.name, editing.links = code, name, cleaned
            editing.desktop_app = desktop_app
            item = editing
        else:
            item = Shortcut(code, name, cleaned, desktop_app=desktop_app)
            self.items.append(item)
        self.save()
        return item

    def delete(self, item: Shortcut) -> None:
        self.items.remove(item)
        self.save()

    def used(self, item: Shortcut) -> None:
        item.uses += 1
        self.save()


# ---------------------------------------------------------------- matching
@dataclass
class Result:
    kind: str                        # shortcut | command | add
    text: str                        # main line
    detail: str                      # second line
    item: Shortcut | None = None
    code: str = ""                   # for "add" and "command"


def score(query: str, s: Shortcut) -> float:
    q = clean_code(query)
    if not q:
        return 1.0
    code, name = s.code, s.name.lower()
    if code == q:
        return 100
    if code.startswith(q):
        return 80 - (len(code) - len(q))
    if name == q:
        return 75
    if name.startswith(q) or any(w.startswith(q) for w in name.split()):
        return 60
    if q in name or q in code:
        return 40
    return 0


def search(query: str, store: Store) -> list[Result]:
    q = clean_code(query)
    scored = [(score(q, s), s.uses, s) for s in store.items]
    hits = [t for t in scored if t[0] > 0]
    if not hits and q and store.items:          # typo: closest-looking codes/names
        hits = [(r * 10, s.uses, s) for s in store.items
                if (r := max(difflib.SequenceMatcher(None, q, w).ratio()
                             for w in (s.code, s.name.lower()))) >= 0.5]
    hits.sort(key=lambda t: (t[0], t[1]), reverse=True)
    out = [Result("shortcut", s.name, f"{s.code}   ·   {s.describe()}", s)
           for _, _, s in hits[:MAX_RESULTS]]

    for word, desc in COMMANDS.items():          # commands show only when typed
        if q and len(q) >= 2 and word.startswith(q):
            out.insert(0 if q == word else len(out), Result("command", word, desc, code=word))
    if q and q not in COMMANDS and not store.find(q):
        out.append(Result("add", f'Add a new shortcut "{q}"',
                          "Opens a small window where you paste the link", code=q))
    if not q:
        out.append(Result("command", "edit", COMMANDS["edit"], code="edit"))
    return out


def pretty_link(link: str) -> str:
    for p in ("https://", "http://"):
        if link.lower().startswith(p):
            link = link[len(p):]
    return link.removeprefix("www.").rstrip("/")


# ---------------------------------------------------------------- opening things
def open_links(links: list[str], desktop_app: bool = False) -> None:
    """Open every link of a shortcut. Websites open as tabs in the default browser.
    Missing files/folders are reported before anything opens."""
    for link in links:
        if link_kind(link) != "web" and not os.path.exists(expand(link)):
            raise FileNotFoundError(f"Can't find:\n{expand(link)}\n\n"
                                    "It may have been moved or renamed.")
    if desktop_app:
        # One link and the box ticked: trust the person, whatever the link looks like.
        links = [desktop_link(l, force=len(links) == 1) for l in links]
    open_link(links[0])
    if len(links) > 1:
        def rest() -> None:
            # A short pause lets the browser open its window before more tabs arrive,
            # so they all land in the same window.
            time.sleep(1.0)
            for link in links[1:]:
                try:
                    open_link(link)
                except Exception as exc:
                    log(f"Could not open {link}: {exc}")
                time.sleep(0.3)
        threading.Thread(target=rest, daemon=True).start()


def open_link(link: str) -> None:
    kind = link_kind(link)
    if kind == "web":
        url = clean_link(link)
        if IS_WINDOWS:
            os.startfile(url)        # the person's default browser
        else:
            webbrowser.open(url)
        return
    path = expand(link)
    if not os.path.exists(path):
        raise FileNotFoundError(f"Can't find:\n{path}\n\nIt may have been moved or renamed.")
    if IS_WINDOWS:
        os.startfile(path)
    else:
        webbrowser.open(Path(path).as_uri())


# ---------------------------------------------------------------- start with Windows
RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"


def launch_command() -> str:
    if getattr(sys, "frozen", False):                       # the packaged .exe
        return f'"{sys.executable}"'
    pyw = Path(sys.executable).with_name("pythonw.exe")
    py = pyw if pyw.exists() else Path(sys.executable)
    return f'"{py}" "{Path(__file__).resolve()}"'


def startup_enabled() -> bool:
    if not IS_WINDOWS:
        return False
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY) as k:
            winreg.QueryValueEx(k, APP_NAME)
            return True
    except OSError:
        return False


def set_startup(on: bool, command: str | None = None) -> None:
    if not IS_WINDOWS:
        return
    import winreg
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY, 0, winreg.KEY_SET_VALUE) as k:
        if on:
            winreg.SetValueEx(k, APP_NAME, 0, winreg.REG_SZ, command or launch_command())
        else:
            try:
                winreg.DeleteValue(k, APP_NAME)
            except FileNotFoundError:
                pass


# ---------------------------------------------------------------- Windows plumbing
def hotkey_thread(events: "queue.Queue[str]") -> None:
    """Listen for Alt+Space (or Alt+Shift+Space if another program holds it)."""
    import ctypes
    from ctypes import wintypes
    user32 = ctypes.windll.user32
    MOD_ALT, MOD_SHIFT, MOD_NOREPEAT, VK_SPACE, WM_HOTKEY = 0x1, 0x4, 0x4000, 0x20, 0x312
    if user32.RegisterHotKey(None, 1, MOD_ALT | MOD_NOREPEAT, VK_SPACE):
        events.put("hotkey:Alt+Space")
    elif user32.RegisterHotKey(None, 1, MOD_ALT | MOD_SHIFT | MOD_NOREPEAT, VK_SPACE):
        log("Alt+Space is held by another program; using Alt+Shift+Space")
        events.put("hotkey:Alt+Shift+Space")
    else:
        events.put("hotkey:none")
        return
    msg = wintypes.MSG()
    while user32.GetMessageW(ctypes.byref(msg), None, 0, 0) != 0:
        if msg.message == WM_HOTKEY:
            events.put("show")


def force_foreground(hwnd: int) -> None:
    """Windows stops background apps stealing focus; this is the usual workaround."""
    import ctypes
    user32, kernel32 = ctypes.windll.user32, ctypes.windll.kernel32
    fg_thread = user32.GetWindowThreadProcessId(user32.GetForegroundWindow(), None)
    me = kernel32.GetCurrentThreadId()
    if fg_thread and fg_thread != me:
        user32.AttachThreadInput(fg_thread, me, True)
        user32.SetForegroundWindow(hwnd)
        user32.AttachThreadInput(fg_thread, me, False)
    else:
        user32.SetForegroundWindow(hwnd)


_mutex = None


def already_running() -> bool:
    if not IS_WINDOWS:
        return False
    import ctypes
    global _mutex
    _mutex = ctypes.windll.kernel32.CreateMutexW(None, False, "AltSpaceShortcutsMutex")
    return ctypes.windll.kernel32.GetLastError() == 183      # ERROR_ALREADY_EXISTS


def message_box(text: str, title: str = APP_NAME) -> None:
    if IS_WINDOWS:
        import ctypes
        ctypes.windll.user32.MessageBoxW(None, text, title, 0x40)
    else:
        print(f"{title}: {text}")


def resource(name: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / name


# ---------------------------------------------------------------- tray icon
def start_tray(events: "queue.Queue[str]", hotkey_label) -> object | None:
    """A small icon by the clock with a right-click menu. Optional."""
    try:
        import pystray
        from PIL import Image
    except ImportError:
        return None
    try:
        image = Image.open(resource("icon.png"))
    except OSError:
        image = Image.new("RGB", (64, 64), "#2563EB")
    menu = pystray.Menu(
        pystray.MenuItem(lambda _: f"Open search  ({hotkey_label()})",
                         lambda: events.put("show"), default=True),
        pystray.MenuItem("Manage shortcuts...", lambda: events.put("edit")),
        pystray.MenuItem("Start with Windows", lambda: events.put("toggle-startup"),
                         checked=lambda _: startup_enabled()),
        pystray.MenuItem("Help", lambda: events.put("help")),
        pystray.Menu.SEPARATOR,
        pystray.MenuItem("Quit", lambda: events.put("quit")),
    )
    icon = pystray.Icon("AltSpaceShortcuts", image, APP_NAME, menu)
    threading.Thread(target=icon.run, daemon=True).start()
    return icon


# ---------------------------------------------------------------- the app
HELP_TEXT = """\
HOW TO USE

1. Press Alt+Space anywhere (on the desktop, in a browser, anywhere).
2. Type your shortcut code, for example  yt
3. Press Enter. YouTube opens.

Use the Up and Down arrows to pick a different match. Esc closes the box.

ADD, CHANGE OR DELETE SHORTCUTS

• Type  edit  in the box and press Enter, or right-click the icon by the clock
  and choose "Manage shortcuts".
• Quick add: type a new code in the box (for example  news ) and pick
  "Add a new shortcut".

Excel, Word or PowerPoint files on SharePoint/OneDrive can open straight in the
desktop app: tick "Open ... in the desktop app" in the Add/Change window.

A shortcut can open a website, a file or a folder. It can also open several
at once: in the Add/Change window, put each link on its own line. Try  news .

TURNING IT OFF

Type  quit  in the box, or right-click the icon by the clock and choose Quit.
"Start with Windows" (in the same menu, or in Manage shortcuts) makes it start
by itself every time you turn on your computer."""


class App:
    # colors: white cards, soft grey input, blue accent
    BG, CARD, INPUT, BORDER = "#FFFFFF", "#FFFFFF", "#F1F3F6", "#D9DDE3"
    FG, DIM, ACCENT, SEL = "#1F2328", "#6B7280", "#2563EB", "#E8F0FE"
    KIND_ICONS = {"web": "🌐", "folder": "📁", "file": "📄", "many": "🗂"}

    def __init__(self, store: Store | None = None) -> None:
        import tkinter as tk
        from tkinter import ttk
        self.tk, self.ttk = tk, ttk
        self.store = store or Store()
        self.events: queue.Queue[str] = queue.Queue()
        self.results: list[Result] = []
        self.sel = 0
        self.hotkey = "Alt+Space"
        self.manager = None

        self.root = root = tk.Tk()
        root.withdraw()
        root.title(APP_NAME)
        try:
            root.iconbitmap(default=str(resource("icon.ico")))
        except Exception:
            pass
        self.font = "Segoe UI" if IS_WINDOWS else "DejaVu Sans"
        self._build_popup()

        if IS_WINDOWS:
            threading.Thread(target=hotkey_thread, args=(self.events,), daemon=True).start()
        self.tray = start_tray(self.events, lambda: self.hotkey)
        root.after(50, self._poll)

    # ------------------------------------------------ the Alt+Space box
    def _build_popup(self) -> None:
        tk = self.tk
        self.pop = pop = tk.Toplevel(self.root)
        pop.withdraw()
        pop.overrideredirect(True)
        pop.attributes("-topmost", True)
        pop.configure(bg=self.BORDER)
        inner = tk.Frame(pop, bg=self.CARD, padx=14, pady=12)
        inner.pack(padx=1, pady=1, fill="both", expand=True)

        head = tk.Frame(inner, bg=self.CARD)
        head.pack(fill="x")
        tk.Label(head, text="⚡ Shortcuts", bg=self.CARD, fg=self.FG,
                 font=(self.font, 11, "bold")).pack(side="left")
        gear = tk.Label(head, text="✎ Manage", bg=self.CARD, fg=self.ACCENT, cursor="hand2",
                        font=(self.font, 9))
        gear.pack(side="right")
        gear.bind("<Button-1>", lambda e: (self.hide(), self.open_manager()))

        box = tk.Frame(inner, bg=self.INPUT, padx=10, pady=6, highlightthickness=1,
                       highlightbackground=self.ACCENT, highlightcolor=self.ACCENT)
        box.pack(fill="x", pady=(8, 6))
        self.var = tk.StringVar()
        self.entry = tk.Entry(box, textvariable=self.var, font=(self.font, 15), width=40,
                              bg=self.INPUT, fg=self.FG, insertbackground=self.FG,
                              relief="flat", highlightthickness=0)
        self.entry.pack(fill="x")

        self.list = tk.Frame(inner, bg=self.CARD)
        self.list.pack(fill="x")
        self.hint = tk.Label(inner, bg=self.CARD, fg=self.DIM, font=(self.font, 8), anchor="w",
                             text="Enter open   ·   ↑↓ choose   ·   Esc close   ·   type  edit  to change shortcuts")
        self.hint.pack(fill="x", pady=(6, 0))

        self.var.trace_add("write", lambda *_: self.refresh())
        self.entry.bind("<Return>", lambda e: self.choose())
        self.entry.bind("<Escape>", lambda e: self.hide())
        self.entry.bind("<Down>", lambda e: self.move(1))
        self.entry.bind("<Up>", lambda e: self.move(-1))
        pop.bind("<FocusOut>", lambda e: pop.after(150, self._hide_if_unfocused))

    def show(self) -> None:
        pop = self.pop
        self.var.set("")
        self.refresh()
        pop.update_idletasks()
        w = pop.winfo_reqwidth()
        x = (pop.winfo_screenwidth() - w) // 2
        y = pop.winfo_screenheight() // 4
        pop.geometry(f"+{x}+{y}")
        pop.deiconify()
        pop.lift()
        pop.update()
        if IS_WINDOWS:
            try:
                force_foreground(int(pop.frame(), 16))
            except Exception:
                pass
        pop.focus_force()
        self.entry.focus_set()

    def hide(self) -> None:
        self.pop.withdraw()

    def _hide_if_unfocused(self) -> None:
        if self.pop.winfo_viewable() and self.pop.focus_get() is None:
            self.hide()

    def refresh(self) -> None:
        tk = self.tk
        self.results = search(self.var.get(), self.store)
        self.sel = 0
        for child in self.list.winfo_children():
            child.destroy()
        self.rows = []
        for i, r in enumerate(self.results):
            row = tk.Frame(self.list, bg=self.CARD, padx=8, pady=4, cursor="hand2")
            row.pack(fill="x", pady=1)
            if r.kind == "shortcut":
                icon = self.KIND_ICONS.get(r.item.kind(), "•")
            else:
                icon = "＋" if r.kind == "add" else "⚙"
            a = tk.Label(row, text=icon, bg=self.CARD, fg=self.FG, font=(self.font, 12), width=2)
            a.pack(side="left")
            col = tk.Frame(row, bg=self.CARD)
            col.pack(side="left", fill="x", expand=True)
            b = tk.Label(col, text=r.text, bg=self.CARD, fg=self.FG, anchor="w",
                         font=(self.font, 11, "bold" if r.kind == "shortcut" else "normal"))
            b.pack(fill="x")
            c = tk.Label(col, text=r.detail[:70], bg=self.CARD, fg=self.DIM, anchor="w",
                         font=(self.font, 9))
            c.pack(fill="x")
            for wdg in (row, a, col, b, c):
                wdg.bind("<Button-1>", lambda e, i=i: (self._select(i), self.choose()))
                wdg.bind("<Enter>", lambda e, i=i: self._select(i))
            self.rows.append((row, a, col, b, c))
        self._paint()

    def _select(self, i: int) -> None:
        self.sel = i
        self._paint()

    def _paint(self) -> None:
        for i, widgets in enumerate(self.rows):
            bg = self.SEL if i == self.sel else self.CARD
            for wdg in widgets:
                wdg.configure(bg=bg)

    def move(self, step: int) -> str:
        if self.results:
            self.sel = (self.sel + step) % len(self.results)
            self._paint()
        return "break"

    def choose(self) -> None:
        if not self.results:
            return
        r = self.results[self.sel]
        self.hide()
        if r.kind == "shortcut":
            try:
                open_links(r.item.links, r.item.desktop_app)
                self.store.used(r.item)
            except Exception as exc:
                log(f"Could not open {r.item.links}: {exc}")
                self.alert(f"Couldn't open {r.item.name}.\n\n{exc}\n\n"
                           "Type  edit  to fix the link.", error=True)
        elif r.kind == "add":
            self.edit_dialog(None, code=r.code)
        else:
            self.events.put(r.code)

    # ------------------------------------------------ manage window
    def open_manager(self) -> None:
        tk, ttk = self.tk, self.ttk
        if self.manager and self.manager.winfo_exists():
            self.manager.deiconify()
            self.manager.lift()
            self.manager.focus_force()
            return
        self.manager = win = tk.Toplevel(self.root)
        win.title(f"{APP_NAME} {VERSION} – Manage shortcuts")
        win.configure(bg=self.BG, padx=16, pady=14)
        win.minsize(620, 420)

        tk.Label(win, text="Your shortcuts", bg=self.BG, fg=self.FG,
                 font=(self.font, 14, "bold")).pack(anchor="w")
        tk.Label(win, bg=self.BG, fg=self.DIM, font=(self.font, 9), justify="left",
                 text=f"Press {self.hotkey}, type a code, press Enter. "
                      "Double-click a row to change it.").pack(anchor="w", pady=(2, 10))

        style = ttk.Style(win)
        style.configure("Shortcuts.Treeview", rowheight=28, font=(self.font, 10))
        style.configure("Shortcuts.Treeview.Heading", font=(self.font, 10, "bold"))
        frame = tk.Frame(win, bg=self.BG)
        frame.pack(fill="both", expand=True)
        tree = ttk.Treeview(frame, columns=("code", "name", "link"), show="headings",
                            style="Shortcuts.Treeview", selectmode="browse")
        for col, text, width in (("code", "Code", 110),
                                 ("name", "Name", 190), ("link", "Opens", 320)):
            tree.heading(col, text=text)
            tree.column(col, width=width, anchor="w")
        scroll = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.tree = tree

        buttons = tk.Frame(win, bg=self.BG)
        buttons.pack(fill="x", pady=(12, 0))
        ttk.Button(buttons, text="＋  Add new", command=lambda: self.edit_dialog(None)
                   ).pack(side="left")
        ttk.Button(buttons, text="✎  Change", command=self._edit_selected
                   ).pack(side="left", padx=6)
        ttk.Button(buttons, text="🗑  Delete", command=self._delete_selected).pack(side="left")
        ttk.Button(buttons, text="Test it", command=self._test_selected
                   ).pack(side="left", padx=6)

        self.startup_var = tk.BooleanVar(value=startup_enabled())
        ttk.Checkbutton(buttons, text="Start with Windows", variable=self.startup_var,
                        command=lambda: self._set_startup(self.startup_var.get())
                        ).pack(side="right")

        tree.bind("<Double-1>", lambda e: self._edit_selected())
        tree.bind("<Delete>", lambda e: self._delete_selected())
        tree.bind("<Return>", lambda e: self._edit_selected())
        self._fill_tree()
        win.update_idletasks()
        win.geometry(f"+{(win.winfo_screenwidth() - win.winfo_width()) // 2}+120")
        win.lift()
        win.focus_force()

    def _fill_tree(self, select: Shortcut | None = None) -> None:
        if not (self.manager and self.manager.winfo_exists()):
            return
        tree = self.tree
        tree.delete(*tree.get_children())
        self._rows = {}
        for s in sorted(self.store.items, key=lambda s: s.code):
            iid = tree.insert("", "end", values=(s.code, s.name, s.describe()))
            self._rows[iid] = s
            if s is select:
                tree.selection_set(iid)
                tree.see(iid)

    def _selected(self) -> Shortcut | None:
        sel = self.tree.selection()
        if not sel:
            self.alert("Click a shortcut in the list first.", parent=self.manager)
            return None
        return self._rows.get(sel[0])

    def _edit_selected(self) -> None:
        item = self._selected()
        if item:
            self.edit_dialog(item)

    def _delete_selected(self) -> None:
        from tkinter import messagebox
        item = self._selected()
        if item and messagebox.askyesno(
                APP_NAME, f'Delete the shortcut "{item.code}" ({item.name})?',
                parent=self.manager):
            self.store.delete(item)
            self._fill_tree()

    def _test_selected(self) -> None:
        item = self._selected()
        if item:
            try:
                open_links(item.links, item.desktop_app)
            except Exception as exc:
                self.alert(f"Couldn't open it.\n\n{exc}", error=True, parent=self.manager)

    def _set_startup(self, on: bool) -> None:
        try:
            set_startup(on)
        except OSError as exc:
            self.alert(f"Couldn't change that setting.\n\n{exc}", error=True)
        if self.manager and self.manager.winfo_exists():
            self.startup_var.set(startup_enabled())
        if self.tray:
            self.tray.update_menu()

    # ------------------------------------------------ add / change one shortcut
    def edit_dialog(self, item: Shortcut | None, code: str = "") -> None:
        tk, ttk = self.tk, self.ttk
        from tkinter import filedialog
        parent = self.manager if (self.manager and self.manager.winfo_exists()) else self.root
        dlg = tk.Toplevel(parent)
        dlg.title("Change shortcut" if item else "Add a shortcut")
        dlg.configure(bg=self.BG, padx=18, pady=16)
        dlg.resizable(False, False)
        dlg.attributes("-topmost", True)

        code_var = tk.StringVar(value=item.code if item else code)
        name_var = tk.StringVar(value=item.name if item else "")

        def field(label: str, hint: str, var, row: int, width: int = 40):
            tk.Label(dlg, text=label, bg=self.BG, fg=self.FG, font=(self.font, 10, "bold")
                     ).grid(row=row, column=0, sticky="w", pady=(8, 0))
            tk.Label(dlg, text=hint, bg=self.BG, fg=self.DIM, font=(self.font, 8)
                     ).grid(row=row + 1, column=0, columnspan=3, sticky="w")
            e = ttk.Entry(dlg, textvariable=var, width=width, font=(self.font, 11))
            e.grid(row=row + 2, column=0, sticky="we")
            return e

        e_code = field("Code", "The short thing you'll type after Alt+Space, like  yt", code_var, 0, 16)
        e_code.grid(sticky="w")
        field("Name", "Any name that helps you remember it (optional)", name_var, 3)
        tk.Label(dlg, text="Opens", bg=self.BG, fg=self.FG, font=(self.font, 10, "bold")
                 ).grid(row=6, column=0, sticky="w", pady=(8, 0))
        tk.Label(dlg, bg=self.BG, fg=self.DIM, font=(self.font, 8), justify="left", text=(
            "Paste a web address, or use the buttons to pick a file or folder.\n"
            "Want this code to open several tabs at once? Put each link on its own line.")
                 ).grid(row=7, column=0, columnspan=3, sticky="w")
        e_link = tk.Text(dlg, width=52, height=5, font=(self.font, 10), wrap="none",
                         relief="solid", borderwidth=1, highlightthickness=0, undo=True)
        e_link.grid(row=8, column=0, sticky="we")
        if item:
            e_link.insert("1.0", "\n".join(item.links))

        def links_text() -> str:
            return e_link.get("1.0", "end")

        pick = tk.Frame(dlg, bg=self.BG)
        pick.grid(row=9, column=0, sticky="w", pady=(6, 0))

        def browse(folder: bool) -> None:
            path = (filedialog.askdirectory(parent=dlg) if folder
                    else filedialog.askopenfilename(parent=dlg))
            if path:
                current = links_text().rstrip()
                e_link.delete("1.0", "end")
                e_link.insert("1.0", (current + "\n" if current else "") + os.path.normpath(path))
                if not name_var.get().strip():
                    name_var.set(Path(path).name)

        ttk.Button(pick, text="📄 Add a file...", command=lambda: browse(False)).pack(side="left")
        ttk.Button(pick, text="📁 Add a folder...", command=lambda: browse(True)
                   ).pack(side="left", padx=6)

        # Excel/Word/PowerPoint files on SharePoint or OneDrive
        desktop = tk.BooleanVar(value=item.desktop_app if item else False)
        touched = {"box": bool(item and item.desktop_app)}
        ttk.Checkbutton(dlg, variable=desktop, command=lambda: touched.update(box=True),
                        text="Open Excel, Word and PowerPoint files in the desktop app "
                             "(not the browser)").grid(row=10, column=0, sticky="w", pady=(12, 0))
        note = tk.Label(dlg, bg=self.BG, fg=self.DIM, font=(self.font, 8), justify="left",
                        wraplength=430, text=(
                            "For files on SharePoint or OneDrive. If one still opens in the "
                            "browser, open it in Excel once, click File → Info → Copy path, "
                            "and paste that link here instead."))
        note.grid(row=11, column=0, sticky="w")

        def links_changed(_=None) -> None:
            e_link.edit_modified(False)
            if not touched["box"] and any(is_cloud_office(l) for l in split_links(links_text())):
                desktop.set(True)          # looks like SharePoint Excel etc.: suggest it

        e_link.bind("<<Modified>>", links_changed)

        error = tk.Label(dlg, text="", bg=self.BG, fg="#B91C1C", font=(self.font, 9),
                         wraplength=380, justify="left")
        error.grid(row=12, column=0, sticky="w", pady=(10, 0))

        def save() -> None:
            msg = self.store.problem(code_var.get(), name_var.get(), links_text(), item)
            if msg:
                error.config(text=msg)
                return
            saved = self.store.upsert(code_var.get(), name_var.get(), links_text(), item,
                                      desktop_app=desktop.get())
            dlg.destroy()
            self._fill_tree(select=saved)

        bar = tk.Frame(dlg, bg=self.BG)
        bar.grid(row=13, column=0, sticky="e", pady=(12, 0))
        ttk.Button(bar, text="Cancel", command=dlg.destroy).pack(side="right")
        ttk.Button(bar, text="Save", command=save).pack(side="right", padx=6)
        dlg.bind("<Return>", lambda e: None if e.widget is e_link else save())
        e_link.bind("<Control-Return>", lambda e: (save(), "break")[1])
        dlg.bind("<Escape>", lambda e: dlg.destroy())

        dlg.update_idletasks()
        dlg.geometry(f"+{(dlg.winfo_screenwidth() - dlg.winfo_width()) // 2}+160")
        dlg.lift()
        dlg.focus_force()
        (e_link if code_var.get() else e_code).focus_set()

    # ------------------------------------------------ small windows
    def alert(self, text: str, error: bool = False, parent=None) -> None:
        from tkinter import messagebox
        (messagebox.showerror if error else messagebox.showinfo)(
            APP_NAME, text, parent=parent or self.root)

    def show_help(self) -> None:
        tk, ttk = self.tk, self.ttk
        win = tk.Toplevel(self.root)
        win.title(f"{APP_NAME} {VERSION} – Help")
        win.configure(bg=self.BG, padx=20, pady=16)
        win.attributes("-topmost", True)
        text = HELP_TEXT.replace("Alt+Space", self.hotkey)
        tk.Label(win, text=text, bg=self.BG, fg=self.FG, justify="left",
                 font=(self.font, 10)).pack(anchor="w")
        ttk.Button(win, text="OK", command=win.destroy).pack(anchor="e", pady=(12, 0))
        win.lift()
        win.focus_force()

    def welcome(self) -> None:
        """First run only: explain the hotkey and offer to start with Windows."""
        tk, ttk = self.tk, self.ttk
        win = tk.Toplevel(self.root)
        win.title(f"Welcome to {APP_NAME}")
        win.configure(bg=self.BG, padx=24, pady=20)
        win.attributes("-topmost", True)
        win.resizable(False, False)
        tk.Label(win, text="You're all set! 🎉", bg=self.BG, fg=self.FG,
                 font=(self.font, 16, "bold")).pack(anchor="w")
        tk.Label(win, bg=self.BG, fg=self.FG, justify="left", font=(self.font, 10), text=(
            f"Press  {self.hotkey}  anywhere, type a code and press Enter.\n\n"
            "Try it now: press it and type  yt  to open YouTube.\n\n"
            "To add your own, type  edit  in the box, or right-click the\n"
            "⚡ icon next to the clock (it may hide under the  ^  arrow)."
        )).pack(anchor="w", pady=(10, 12))
        startup = tk.BooleanVar(value=True)
        ttk.Checkbutton(win, text="Start automatically when I turn on my computer",
                        variable=startup).pack(anchor="w")

        def done() -> None:
            self._set_startup(startup.get())
            self.store.settings["first_run"] = False
            self.store.save()
            win.destroy()

        bar = tk.Frame(win, bg=self.BG)
        bar.pack(fill="x", pady=(16, 0))
        ttk.Button(bar, text="Got it", command=done).pack(side="right")
        ttk.Button(bar, text="Add my shortcuts now", command=lambda: (done(), self.open_manager())
                   ).pack(side="right", padx=6)
        win.protocol("WM_DELETE_WINDOW", done)
        win.update_idletasks()
        win.geometry(f"+{(win.winfo_screenwidth() - win.winfo_width()) // 2}+160")
        win.lift()
        win.focus_force()

    # ------------------------------------------------ events
    def _poll(self) -> None:
        try:
            while True:
                self.handle(self.events.get_nowait())
        except queue.Empty:
            pass
        self.root.after(50, self._poll)

    def handle(self, ev: str) -> None:
        if ev == "show":
            self.show()
        elif ev == "edit":
            self.open_manager()
        elif ev == "help":
            self.show_help()
        elif ev == "toggle-startup":
            self._set_startup(not startup_enabled())
        elif ev == "quit":
            self.quit()
        elif ev.startswith("hotkey:"):
            key = ev.split(":", 1)[1]
            if key == "none":
                self.alert("Alt+Space and Alt+Shift+Space are both being used by another "
                           "program, so the search box can't open with a key.\n\n"
                           "If you use PowerToys, open PowerToys Settings → PowerToys Run "
                           "and turn it off or change its shortcut, then start this app again.\n\n"
                           "You can still open the box from the ⚡ icon by the clock.", error=True)
                self.hotkey = "the ⚡ tray icon"
            else:
                if key != "Alt+Space":
                    self.alert("Another program (often PowerToys Run) is already using "
                               "Alt+Space, so this app will use  Alt+Shift+Space  instead.\n\n"
                               "To get Alt+Space back, turn off PowerToys Run's shortcut "
                               "and restart this app.")
                self.hotkey = key
                if self.store.settings.get("first_run"):
                    self.welcome()

    def quit(self) -> None:
        if self.tray:
            try:
                self.tray.stop()
            except Exception:
                pass
        self.root.destroy()

    def run(self) -> None:
        if not IS_WINDOWS and self.store.settings.get("first_run"):
            self.root.after(200, self.welcome)
        self.root.mainloop()


# ---------------------------------------------------------------- self-install (.exe only)
def install_dir() -> Path:
    return Path(os.environ.get("LOCALAPPDATA", Path.home())) / "Programs" / APP_NAME


def install_self() -> bool:
    """When the downloaded .exe is opened from anywhere else (like Downloads),
    copy it to its own folder, add a Start menu entry, and run that copy.
    Returns True if this copy should now exit."""
    import shutil
    import subprocess
    if not (IS_WINDOWS and getattr(sys, "frozen", False)):
        return False
    here, target = Path(sys.executable).resolve(), install_dir() / "Alt Space Shortcuts.exe"
    if here == target.resolve():
        return False
    target.parent.mkdir(parents=True, exist_ok=True)
    for attempt in range(6):
        try:
            shutil.copy2(here, target)
            break
        except OSError as exc:
            if not target.exists():
                log(f"Install copy failed: {exc}")
                return False         # can't install; just run from here
            # An older copy is running and locks the file: close it, then update it.
            # Your shortcuts are saved separately, so nothing is lost.
            log(f"Updating: closing the running copy ({exc})")
            subprocess.run(["taskkill", "/f", "/im", target.name, "/fi", f"PID ne {os.getpid()}"],
                           creationflags=0x08000000, capture_output=True)
            time.sleep(1.0)
    else:
        message_box("Couldn't update Alt Space Shortcuts because the old version is still "
                    "running.\n\nRestart your computer, then open this download again.")
        return True
    menu = Path(os.environ.get("APPDATA", "")) / r"Microsoft\Windows\Start Menu\Programs"
    lnk = str(menu / f"{APP_NAME}.lnk").replace("'", "''")
    exe = str(target).replace("'", "''")
    ps = (f"$s=(New-Object -ComObject WScript.Shell).CreateShortcut('{lnk}');"
          f"$s.TargetPath='{exe}';$s.Save()")
    try:
        subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                       creationflags=0x08000000, timeout=20)
    except Exception as exc:
        log(f"Start menu shortcut failed: {exc}")
    if startup_enabled():            # keep "Start with Windows" pointing at the new copy
        try:
            set_startup(True, f'"{target}"')
        except OSError:
            pass
    subprocess.Popen([str(target)], close_fds=True)
    return True


def main() -> None:
    if install_self():
        return
    if already_running():
        message_box("Alt Space Shortcuts is already running.\n\n"
                    "Press Alt+Space to search, or right-click the ⚡ icon by the clock.")
        return
    try:
        App().run()
    except Exception as exc:      # last resort: tell the person instead of vanishing
        import traceback
        log(traceback.format_exc())
        message_box(f"Something went wrong and the app had to close.\n\n{exc}\n\n"
                    f"Details were saved in {data_dir() / 'log.txt'}")


if __name__ == "__main__":
    main()
