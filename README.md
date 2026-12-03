# Font Manager for PowerPoint (add-in)

> **AI-assisted project.** This codebase was created with [Claude](https://claude.com/claude-code)
> (Anthropic), directed and reviewed by a human author. The whole path (get the deck bytes, scan
> them, probe what's installed, fetch a missing font and save it) is **verified
> running inside real PowerPoint for Mac** (16.112, WKWebView). PowerPoint for
> Windows and PowerPoint on the web are in the manifest's host list but **haven't
> been tested**. See [Status](#status).

An Office task-pane add-in that does, inside PowerPoint, what
[pptx-font-manager](https://github.com/stoatworks-labs/pptx-font-manager) does in
a browser: works out which fonts a deck **actually** uses, checks which of those
are installed on the machine looking at it, and offers the missing ones as proper
downloads, metric-compatible substitutes, or a sidecar `.zip`. Handy for when a deck
turns up on the show machine looking nothing like it did on the presenter's laptop.

One add-in covers **PowerPoint 2016+ (Windows), 2019+ (Mac), on the web, and
Microsoft 365**, and the manifest validator confirms the set.

The [project page](https://stoatworks-labs.com/software/pptx-font-manager-addin/) has the
downloads.

## Install

Run the installer for your machine. Each one adds Font Manager to PowerPoint for
your user account only, with no admin password, and needs PowerPoint closed.

- **Mac:** [`Font-Manager-for-PowerPoint.pkg`](https://github.com/stoatworks-labs/pptx-font-manager-addin/releases/latest/download/Font-Manager-for-PowerPoint.pkg),
  signed and notarised. When macOS asks whether Installer may access data from
  other apps, choose **Allow**: that's it reaching PowerPoint's add-ins folder.
  Open PowerPoint and a deck, then
  **Home ▸ Add-ins ▸ Developer Add-ins ▸ Font Manager**. That also puts a
  *Font Manager* button on the Home tab, but only until PowerPoint quits: the
  next time, it's Home ▸ Add-ins again. To remove it, run
  [`Uninstall-Font-Manager-for-PowerPoint.pkg`](https://github.com/stoatworks-labs/pptx-font-manager-addin/releases/latest/download/Uninstall-Font-Manager-for-PowerPoint.pkg).
- **Windows:** [`Font-Manager-for-PowerPoint-Setup.exe`](https://github.com/stoatworks-labs/pptx-font-manager-addin/releases/latest/download/Font-Manager-for-PowerPoint-Setup.exe).
  It isn't code-signed yet, so SmartScreen will say it doesn't recognise it
  (**More info ▸ Run anyway**). Remove it from **Settings ▸ Apps ▸ Installed apps**.
  Untested on a real Windows PowerPoint so far.
- **PowerPoint on the web** (or Microsoft 365 on Windows without the installer):
  download [`manifest.xml`](https://pptx-font-manager-addin.stoatworks-labs.com/manifest.xml),
  then **Home ▸ Add-ins ▸ More Add-ins ▸ My Add-ins ▸ Upload My Add-in**.

The add-in itself is hosted at **https://pptx-font-manager-addin.stoatworks-labs.com**,
and all an installer does is point PowerPoint there (see [Installers](#installers)),
so every deploy reaches every installed copy and nobody re-runs an installer to
update. The install page at that address says the same thing.

<!-- downloads:start -->

## Download

**[v0.2.1](https://github.com/stoatworks-labs/pptx-font-manager-addin/releases/tag/v0.2.1)** — prebuilt for macOS and Windows. Pick your platform:

<details>
<summary><b>macOS</b></summary>

| Build | Download | Size |
| --- | --- | --- |
| .pkg installer | [`Font-Manager-for-PowerPoint.pkg`](https://github.com/stoatworks-labs/pptx-font-manager-addin/releases/latest/download/Font-Manager-for-PowerPoint.pkg) | 21 KB |

</details>

<details>
<summary><b>Windows</b></summary>

| Build | Download | Size |
| --- | --- | --- |
| .exe installer | [`Font-Manager-for-PowerPoint-Setup.exe`](https://github.com/stoatworks-labs/pptx-font-manager-addin/releases/latest/download/Font-Manager-for-PowerPoint-Setup.exe) | 202 KB |

</details>

Also in this release:

- [`manifest.xml`](https://github.com/stoatworks-labs/pptx-font-manager-addin/releases/latest/download/manifest.xml) — Office add-in manifest (for PowerPoint on the web), 5 KB
- [`Uninstall-Font-Manager-for-PowerPoint.pkg`](https://github.com/stoatworks-labs/pptx-font-manager-addin/releases/latest/download/Uninstall-Font-Manager-for-PowerPoint.pkg) — Uninstaller for macOS (.pkg), 20 KB

All builds, checksums and release notes: [github.com/stoatworks-labs/pptx-font-manager-addin/releases](https://github.com/stoatworks-labs/pptx-font-manager-addin/releases).

The Windows builds are unsigned, so SmartScreen warns once.

<!-- downloads:end -->

## Status

- **Mac: proven.** On PowerPoint for Mac 16.112, from the hosted build: the pane
  reads the open deck, scans it, reports installed vs missing correctly against
  a python-pptx test deck (one that used only fonts macOS ships — see
  [below](#on-a-mac-the-probe-only-sees-the-fonts-macos-came-with) for what that
  missed), offers Adobe links / substitutes / Google downloads
  for the right rows, and a download raises the native Save dialog and writes a
  valid TrueType file.
- **Windows: untested.** The WebView2 path is the one the add-in exists for (a
  browser tab can't reliably answer "is this font installed" on Windows; see
  pptx-font-manager's notes) and it's never been run, because I haven't got a machine
  with desktop PowerPoint for Windows. The pane carries a Windows-specific note
  about fonts installed after launch; whether it fires correctly is unverified.
- **Web: untested.** The manifest supports it and the CSP allows the Office
  hosts to frame the pane, but nobody's uploaded the manifest to PowerPoint on
  the web yet.

## Why an add-in, and its one honest limit

A browser tab can't see the deck you've got open, and it can't read the machine's
font list without a permission prompt. An add-in gets the deck bytes directly
(`getFileAsync`), with no upload and no drag-drop, and it sits where you're working.

What it **can't** do, and a browser can't either, is query the OS font list
directly. Office.js has no installed-font API, and the task pane is a webview
(WebView2 on Windows, WKWebView on Mac), so the "is it installed here?" check is
the same **canvas width-probe** the web app uses. It can't install anything
either: the add-in offers downloads and a bundle, never an install.

### On a Mac the probe only sees the fonts macOS came with

PowerPoint for Mac's pane is a WKWebView, and a WKWebView resolves only the
fonts Apple ships. Measured on macOS 26.4: Arial, Gill Sans and Helvetica Neue
answer the probe; Aptos and Segoe UI, installed in `/Library/Fonts`, don't. So
on its own the pane reports every font you or Office installed as **missing**,
while PowerPoint is using it quite happily. Nothing in the page can get round
that.

The [PowerPoint Font Manager desktop app](https://github.com/stoatworks-labs/pptx-font-manager#the-desktop-app)
can, because it reads the real font list. Leave it running and the pane asks it
instead: the status line says *Checked against this computer's font list*, and
installed means installed. Without it the pane falls back to the probe and says
so, in a note under the buttons.

The pane reaches the app at `http://127.0.0.1:47538`, and the answer comes back
as a picture, for a dull reason: WebKit won't let an https page `fetch` plain
http, loopback included, but it will load an image. The app only answers this
add-in's own page. Only desktop PowerPoint for Mac asks; Windows and the web
never make the request.

One thing the app will still call missing is a font only Office has. PowerPoint
keeps its cloud fonts (Segoe UI Black, say) in a cache of its own that no other
program can see, so "missing from this Mac" is true even though the deck looks
right in PowerPoint here.

## How the scanner is reused

`src/core`, `src/lib`, `src/platform` and `src/data` are vendored from
pptx-font-manager under [`vendor/pptx-font-manager`](vendor/pptx-font-manager)
via `git subtree`, and imported unchanged through the `@fm/*` alias. To refresh them:

```bash
npm run core:pull    # git subtree pull from stoatworks-labs/pptx-font-manager main
```

The add-in imports the canvas inventory straight from `@fm/platform/fontcheck`,
never through `@fm/platform`, because that pulls in the Tauri desktop bridge the
add-in doesn't want.

## Develop

```bash
npm install
npm run certs         # one-time: trust the localhost dev cert (Office needs HTTPS)
npm run dev           # vite dev server on https://localhost:3000
npm run validate      # Microsoft's schema check of manifest.xml
npm test              # vitest — getFileAsync reassembly, and that manifest.xml is the production one
```

Sideload a **dev** copy (the scripts rewrite the hosted origin to
`https://localhost:3000` on the way in, and `manifest.xml` itself is never edited):

```bash
npm run sideload:mac          # drops a dev manifest in the PowerPoint wef folder (then quit + reopen PPT)
npm run sideload:mac:hosted   # the production manifest instead, to test the live build
npm run sideload:windows      # registers a trusted catalog folder (then restart PPT); -Hosted for production
```

Dev and hosted copies share the add-in `<Id>`, so PowerPoint treats them as one
add-in: sideload one or the other, never both. On Mac the custom
**Home ▸ Font Manager** button appears only once the add-in has been opened via
**Home ▸ Add-ins ▸ Developer Add-ins ▸ Font Manager**, and it doesn't survive a
relaunch: measured on PowerPoint for Mac 16.112.3 (2026-10-24), under the old
script's file name and the installer's alike. Store add-ins keep their buttons;
sideloaded ones don't.

### Two version numbers, on purpose

- `package.json` `version` is the **release** version: the tag, the GitHub
  release, the number in the pane's footer and on the install page.
- `manifest.xml` `<Version>` is the **manifest** version. Office requires it to
  be ≥ 1.0 (the validator rejects `0.x`), and hosts cache manifests by it. Bump
  it when the manifest itself changes in a way a host has to notice (URLs,
  permissions, the ribbon, icons), not on every release.

## Hosting and deploying

`manifest.xml` in this repo **is the production manifest**: every URL in it
points at `https://pptx-font-manager-addin.stoatworks-labs.com`, and
`test/manifest.test.ts` fails if any URL points elsewhere or if that hostname
stops matching `wrangler.toml`. `npm run build` emits `dist/` with the task pane,
the install page, the icons, `_headers` and a copy of the manifest, and
`.github/workflows/deploy.yml` runs `wrangler deploy` on every push to `main` and
then checks the live origin is serving that build. `cf-run npm run deploy` does
the same from a laptop.

The hostname is part of the add-in's identity. The manifest hard-codes it, so
moving it breaks every installed copy until the user sideloads a new manifest.

The CSP in [`public/_headers`](public/_headers) isn't the fleet's usual one, on
purpose: Office.js has to load from `appsforoffice.microsoft.com`, PowerPoint on
the web frames the pane from Microsoft's Office hosts (so no `X-Frame-Options:
DENY`), and font downloads need `raw.githubusercontent.com` and
`cdn.jsdelivr.net` in `connect-src`. `npm run serve:dist` serves the built site
with those headers applied, so a too-narrow policy fails locally rather than in
production.

**Releasing:** bump `package.json` (and the lockfile), commit, tag `vX.Y.Z`, push
the tag. `release.yml` checks the tag against `package.json`, validates the
manifest, builds the Windows installer and attaches both to a published GitHub
release. Then, on the Mac with the signing identity, `npm run installer:mac` and
`gh release upload vX.Y.Z release/*.pkg` add the Mac installer and uninstaller.
Last, run `stoatworks-backend/release/gen-downloads.py --repo pptx-font-manager-addin`
to refresh the Download block above and the website's `downloads.json`.

## Installers

Slido has a proper installer, so people expect one. Slido can do that because
its PowerPoint add-in is the old kind (VBA plus a native library on the Mac,
COM on Windows), and PowerPoint loads those from a folder by design. This is an
Office.js add-in, and Microsoft supports exactly two ways of installing one:
Microsoft Marketplace, and an organisation's admin pushing it from the Microsoft
365 admin centre. Everything else is what Microsoft calls sideloading, "not for
production".

So the installers automate the sideload, and that's all they do:

| | Mac | Windows |
| --- | --- | --- |
| File | `Font-Manager-for-PowerPoint.pkg` | `Font-Manager-for-PowerPoint-Setup.exe` |
| What it does | copies `manifest.xml` into `~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/` as `stoatworks-font-manager.xml` | copies it to `%LOCALAPPDATA%\Programs\Stoatworks\Font Manager for PowerPoint\` and sets `HKCU\Software\Microsoft\Office\16.0\Wef\Developer`, value `<add-in Id>` = that path |
| Same as | Microsoft's `office-addin-dev-settings` on a Mac | the same tool on Windows (read from its 4.0.1 source); not the network-share catalog `sideload-windows.ps1` sets up |
| Rights | your account only, no admin password | your account only, no UAC prompt |
| PowerPoint open? | Installer asks to quit it (`must-close`) | asks you to close it, then Retry |
| Uninstall | `Uninstall-Font-Manager-for-PowerPoint.pkg` | Settings ▸ Apps ▸ Installed apps |
| Signed | Developer ID Installer, notarised and stapled | no: SmartScreen will warn |

Both remove any other copy of the add-in (matched on its `<Id>`, so the old
sideload script's file goes, and nothing else in the folder is touched) before
adding theirs, and the Mac one refuses politely if PowerPoint isn't installed or
has never been opened (its sandbox container, where `wef` lives, doesn't exist
until then). Because the manifest only points at the hosted pane, nobody needs
to run an installer again unless `manifest.xml` itself changes.

```bash
npm run installer:mac            # sign + notarise from ~/.config/stoatworks/release-signing.env
npm run installer:mac:unsigned   # quick local build
npm run installer:windows        # needs makensis (brew install makensis)
```

What has been run, 2026-10-24, on macOS 26.4.1 with PowerPoint for Mac 16.112.3:

- **Mac, from the command line** (`installer -pkg … -target CurrentUserHomeDirectory`,
  no password): install swapped the old script copy for the new file, byte for
  byte the same manifest; the Advanced Exporter's manifest beside it was left
  alone; uninstall removed it; a second uninstall said there was nothing to
  remove. Payload-free packages leave no receipt.
- **Mac, in Installer.app**, from copies carrying a browser's quarantine flag:
  Gatekeeper accepts both (`source=Notarized Developer ID`), and each goes
  straight to a home-folder install with no password. With PowerPoint open, the
  uninstaller asked to close it, **Close Application and Install** quit
  PowerPoint, and the file came out, the Exporter's left alone. With PowerPoint
  closed, the installer put it back.
- **macOS asks first, every time.** Both runs raised "Installer would like to
  access data from other apps" (TCC `kTCCServiceSystemPolicyAppData`, logged
  at 15:58:55 and 16:01:06): writing into PowerPoint's sandbox container counts
  as another app's data. Allow was clicked both times and the grant was
  withdrawn as soon as each install ended, so expect the prompt on every
  install and uninstall. What happens on Don't Allow hasn't been tried; the
  postinstall can't write the file, so expect a failed install. The install
  page and the steps above say to choose Allow. (An earlier note here said there
  was no prompt; the window was on another Space and the log says otherwise.)
- **That run found a bug:** the first build's installation check used
  `system.applications.fromIdentifier()`, which only sees *running* apps, so
  with PowerPoint closed it said PowerPoint wasn't installed. It checks the files
  now (the container, then `/Applications`), logs what it found to
  `/var/log/install.log` as `font-manager: HOME=… container=… app=…`, and
  `test/installer.test.ts` keeps `system.applications` calls out.
- **PowerPoint after the GUI install:** Home ▸ Add-ins lists Font Manager under
  Developer Add-ins, beside the Advanced Exporter. Opening it loads the pane
  from the hosted site, and **Scan this presentation** works (2 used, 2 missing,
  43 script-fallback names ignored on a blank deck), and a **Font Manager**
  button appears on the Home tab. After a relaunch the button is gone again;
  the same happened with the manifest under the old script's file name, so it's
  PowerPoint (16.112.3), not the installer. Each session starts from Home ▸
  Add-ins, and the installer's last page says so.
- **Windows: not run at all.** It compiles with warnings as errors, and its
  payload unpacks to the identical manifest. Whether PowerPoint for Windows
  shows a Developer-key add-in on the Home tab, or only under Add-ins, is
  unverified.

Two build traps:

- **makensis needs a UTF-8 locale.** With `LANG` unset (or `LC_ALL=C`),
  Homebrew's 3.12 dies with `std::bad_alloc` before reading a line, even on an
  empty script. `build-exe.sh` sets one.
- **The .pkg carries `._manifest.xml` and `._postinstall`.** macOS 26 stamps every
  new file with `com.apple.provenance`, `xattr -c` cannot remove it, and
  `pkgbuild` archives it as AppleDouble whatever `COPYFILE_DISABLE` says. They're
  inert: the script only opens `manifest.xml` by name.

## Findings

Measured on PowerPoint for Mac 16.112 on 2026-09-12:

- **`getFileAsync(Compressed)` works and round-trips the deck.** A 9,165,464-byte
  deck came back as three 4 MB slices, reassembled byte for byte, scanned in 8 ms,
  and the canvas probe ran in 14 ms. The scanner found the 4 real fonts and ignored
  43 script-fallback names, the same as the CLI result.
- **It's slow.** That read took ~17 s. The pane scans behind a progress line and
  never blocks, but don't expect it to be instant on a large deck.
- **It re-serialises the document.** On a deck PowerPoint considers slightly
  corrupt, it raises its "couldn't read some content… and removed it" repair
  dialog and returns the *repaired* bytes. That's fine for font scanning; just be
  aware the bytes aren't always identical to the file on disk.
- **File delivery works on Mac.** A blob + `<a download>` click raises a native
  **Save As** dialog in PowerPoint for Mac's WKWebView. WKWebView blocks the
  `window.open` popup fallback, but the anchor path (the one
  [`src/download.ts`](src/download.ts) tries first) works, so the fallback isn't
  needed there. It stays for any host that blocks the anchor.

## Layout

```
manifest.xml          the PRODUCTION manifest — what users sideload, served at /manifest.xml
index.html            install page at the origin's root
taskpane.html         task-pane shell
src/taskpane.ts       Office bootstrap + scan → resolve → render orchestration
src/office-file.ts    getFileAsync + slice reassembly (unit-tested)
src/render.ts         DOM rendering of the result + per-row actions
src/actions.ts        the fix half — fetch real / substitute / build bundle (reuses @fm core)
src/download.ts       hand a produced file to the user (blob, with a webview fallback)
public/icons/         ribbon icons (rendered from pptx-font-manager's icon.svg)
public/_headers       CSP and caching for the Cloudflare assets runtime
wrangler.toml         the Worker and its custom domain
scripts/              sideload for Mac (wef) and Windows (trusted catalog); serve-dist.py
installer/mac/        the .pkg installer and uninstaller: postinstall scripts, distributions, pages
installer/windows/    the NSIS Setup.exe script and its build script
test/                 getFileAsync reassembly; manifest.xml is the production manifest; installer scripts
vendor/pptx-font-manager/  the scanner, via git subtree
```

<!-- attributions:start -->
This project is built on other people's work — see [ATTRIBUTIONS.md](ATTRIBUTIONS.md).
<!-- attributions:end -->
