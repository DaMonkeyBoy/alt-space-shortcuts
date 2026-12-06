# ⚡ Alt Space Shortcuts

Open your favorite websites, files and folders by typing a short code you made up. One code can even open several tabs at once.

Press **Alt+Space** anywhere in Windows, type something like `yt`, press **Enter**, and YouTube opens. You pick the codes, and you can add, change or delete them any time from a simple window. No coding, no settings files.

![The search box](docs/images/search.png)

**Works on:** Windows 10 and 11. Nothing else to install.

---

## Install (about 1 minute)

**1. Download it.** Click here: **[Download AltSpaceShortcuts.exe](https://github.com/DaMonkeyBoy/alt-space-shortcuts/releases/latest/download/AltSpaceShortcuts.exe)**

**2. Open the file** you just downloaded (it's usually in your Downloads folder, or at the bottom or top-right of your browser).

**3. If a blue "Windows protected your PC" box appears**, click **More info**, then **Run anyway**. This shows up for small free apps that aren't from a big company. It's a one-time thing.

**4. A "You're all set!" window appears.** Leave **"Start automatically when I turn on my computer"** ticked and click **Got it**.

![The welcome window](docs/images/welcome.png)

That's it. The app copies itself to a safe spot on your computer and adds itself to the Start menu, so you can delete the download afterwards.

---

## Use it

1. Press **Alt+Space** (hold **Alt**, tap the **Space bar**).
2. Type a code, for example `yt`.
3. Press **Enter**.

- Not sure of the code? Type part of the name, like `you`. The best match is always at the top.
- Use the **Up/Down arrows** to pick a different match.
- Press **Esc** to close the box without opening anything.

It comes with a few examples so you can try it straight away:

| Type | Opens |
|---|---|
| `g` | Google |
| `yt` | YouTube |
| `gm` | Gmail |
| `map` | Google Maps |
| `wx` | Weather |
| `dl` | Your Downloads folder |
| `news` | BBC News, AP News and Reuters, as 3 tabs at once |

Change or delete these however you like.

---

## Add, change or delete shortcuts

### Open the "Your shortcuts" window

Any of these work:
- Press **Alt+Space**, type `edit`, press **Enter**.
- Press **Alt+Space** and click **✎ Manage** in the top-right corner.
- Right-click the **⚡ icon** next to the clock (it may be hidden under the **^** arrow) and choose **Manage shortcuts**.

![The Your shortcuts window](docs/images/manage.png)

### Add a new one

1. Click **＋ Add new**.
2. **Code:** the short thing you'll type, like `news`. Keep it short and easy to remember.
3. **Name:** anything that helps you recognise it, like `BBC News`. (Optional.)
4. **Opens:** paste the web address (for example copy it from your browser's address bar). For a file or folder, click **Add a file...** or **Add a folder...** instead.
5. Click **Save**.

![Adding a shortcut](docs/images/add.png)

> **Even quicker:** press Alt+Space and type a code that doesn't exist yet, like `news`. Pick **Add a new shortcut "news"**, paste the link, and click Save.
>
> ![Quick add](docs/images/quick-add.png)

### Open several tabs with one code

Want `alldv` to open five websites at once? Put each link on its own line in the **Opens** box:

1. Click **＋ Add new** (or double-click an existing shortcut to change it).
2. Type the code, for example `alldv`.
3. In **Opens**, paste the first web address, press **Enter** to start a new line, paste the next one, and so on. You can mix in files and folders with **Add a file...** / **Add a folder...**.
4. Click **Save**.

Now Alt+Space → `alldv` → Enter opens all of them as tabs in your browser. To remove one, delete its line; to add one, add a line.

![One code opening several tabs](docs/images/add-several.png)

### Open SharePoint or OneDrive Excel files straight in Excel

Normally a SharePoint link opens the file in the browser, and you have to click **⋯ → Open in app** every time. This setting skips that step. The file opens in the desktop Excel app (or Word or PowerPoint) directly from SharePoint, so nothing needs to be saved on your computer.

1. In SharePoint, open the file's **⋯** menu, choose **Copy link**, and click **Copy**. (Copying the address from the browser's address bar also works.)
2. Click **＋ Add new**, type a code like `budget`, and paste the link into **Opens**.
3. Make sure **"Open Excel, Word and PowerPoint files in the desktop app"** is ticked. It ticks itself when you paste a SharePoint or OneDrive Office link. Untick it if you'd rather keep that shortcut in the browser.
4. Click **Save**.

The setting belongs to each shortcut, so `budget` can open in Excel while `budgetweb` opens the same file in the browser. Websites in the same shortcut still open in the browser as usual.

![A SharePoint Excel link set to open in the desktop app](docs/images/add-sharepoint.png)

> **If a file still opens in the browser:** some SharePoint "share" links can't be converted. Open the file in Excel once, click **File → Info → Copy path**, and paste that link into the shortcut instead. That kind of link always works.
>
> The first time, Windows or Excel may ask *"Do you want to open this file?"* Tick "always allow" if it's offered, and click **Open** or **Yes**.

### Change one

Double-click it in the list (or click it once, then **✎ Change**). Change the code, name or link, then click **Save**.

### Delete one

Click it once, then click **🗑 Delete** and confirm.

### Check one works

Click it once, then click **Test it**.

Every change is saved straight away. There's nothing to restart.

---

## Turn it on or off

- **Start with Windows:** tick or untick **Start with Windows** in the "Your shortcuts" window, or in the ⚡ icon's right-click menu.
- **Turn it off for now:** press Alt+Space, type `quit`, press Enter. (Or right-click the ⚡ icon and choose **Quit**.)
- **Turn it back on:** open the Start menu and click **Alt Space Shortcuts**.

---

## Something not working?

**Nothing happens when I press Alt+Space.**
The app probably isn't running. Open the Start menu and click **Alt Space Shortcuts**.

**It says Alt+Space is already being used / it uses Alt+Shift+Space instead.**
Another program has Alt+Space. It's usually **PowerToys Run**. Open **PowerToys**, go to **PowerToys Run**, and turn it off or change its shortcut. Then quit this app and open it again from the Start menu. Until then, **Alt+Shift+Space** works.

**A shortcut won't open.**
Open the "Your shortcuts" window, click it, and click **Test it**. If it's a file or folder that was moved or renamed, click **✎ Change**, delete the old line, and use **Add a file...** or **Add a folder...** to point it at the new spot.

**"That code is already used".**
Each code can only open one thing. Pick a different code, or change the old shortcut instead.

**Only some of my tabs opened.**
They open one after another over a second or two, so give it a moment. If your browser was closed, the first tab opens a new window and the rest join it.

**A SharePoint file opens in the browser instead of Excel.**
Make sure the desktop-app box is ticked for that shortcut. If it still opens in the browser, get the link from Excel with **File → Info → Copy path**, as described above. Desktop Office (Microsoft 365) needs to be installed and signed in to the same work account.

**Websites open in the wrong browser.**
Shortcuts open in your default browser. Change it in Windows **Settings → Apps → Default apps**.

---

## Update to a new version

Download and open the new version using the same link as above. It closes the old version and replaces it by itself, and your shortcuts are kept.

To check which version you have, open the "Your shortcuts" window: the version number is in its title bar.

## Uninstall

1. Untick **Start with Windows** in the "Your shortcuts" window.
2. Press Alt+Space, type `quit`, press Enter.
3. Press **Win+R**, paste `%LOCALAPPDATA%\Programs`, press Enter, and delete the **Alt Space Shortcuts** folder.
4. Optional, to also delete your saved shortcuts: press **Win+R**, paste `%APPDATA%`, press Enter, and delete the **Alt Space Shortcuts** folder.
5. To remove it from the Start menu: right-click **Alt Space Shortcuts** there, choose **Open file location**, and delete the shortcut.

---

## For the curious

- Your shortcuts are saved in `%APPDATA%\Alt Space Shortcuts\shortcuts.json`. You never need to open this file, but it's handy to copy to a new computer.
- The whole app is one Python file: [`app/shortcuts.py`](app/shortcuts.py). It uses Python's built-in window toolkit, plus `pystray` for the tray icon.
- **Run from source** (needs Python 3.11 or newer): `pip install -r requirements.txt`, then `pythonw app/shortcuts.py`.
- **Build the .exe yourself:** `pip install pyinstaller -r requirements.txt`, then run the `pyinstaller` command in [`.github/workflows/build.yml`](.github/workflows/build.yml).
- **Make a new release:** change `VERSION` near the top of `app/shortcuts.py` (for example to `1.0.1`) and push to `main`. GitHub builds the .exe on a Windows machine and publishes it as a new release automatically.
- Screenshots in this README are approximate; the real windows use Windows' own look.

MIT licensed. Free to use, share and change.
