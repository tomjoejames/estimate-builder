'use strict';
/*
 * Builds the double-clickable app.
 *
 *   node build.js
 *
 * On macOS this produces  dist/Estimate Builder.app  — double-click it and the
 * browser opens on the estimate builder. It also writes a plain
 * "Estimate Builder.command" and, for Windows, "Estimate Builder.bat".
 *
 * The bundle carries the whole application (server, interface, stationery) but
 * not Node itself: the Node shipped by Homebrew is a small stub that depends on
 * a tree of libraries outside the bundle, so copying it in would produce an app
 * that breaks the moment those move. The launcher locates Node instead, and
 * says clearly what to install if it can't find one.
 */

const fs = require('fs');
const path = require('path');
const { execFileSync } = require('child_process');

const ROOT = __dirname;
const DIST = path.join(ROOT, 'dist');
const APP_NAME = 'Estimate Builder';
const APP = path.join(DIST, APP_NAME + '.app');
const CONTENTS = path.join(APP, 'Contents');
const MACOS = path.join(CONTENTS, 'MacOS');
const RES = path.join(CONTENTS, 'Resources');
const PAYLOAD = path.join(RES, 'app');

// Everything the running app needs. Samples, build tooling and saved data stay out.
const INCLUDE = ['server.js', 'lib', 'public', 'template'];

function rmrf(p) { fs.rmSync(p, { recursive: true, force: true }); }

function copy(src, dest) {
  const stat = fs.statSync(src);
  if (stat.isDirectory()) {
    fs.mkdirSync(dest, { recursive: true });
    for (const name of fs.readdirSync(src)) {
      if (name === '.DS_Store') continue;
      copy(path.join(src, name), path.join(dest, name));
    }
  } else {
    fs.copyFileSync(src, dest);
  }
}

function dirSize(p) {
  let total = 0;
  for (const name of fs.readdirSync(p)) {
    const full = path.join(p, name);
    const st = fs.statSync(full);
    total += st.isDirectory() ? dirSize(full) : st.size;
  }
  return total;
}

// --- the launcher --------------------------------------------------------

/**
 * Finder starts apps with a bare PATH (/usr/bin:/bin:/usr/sbin:/sbin), which is
 * why a bundle that just runs `node` works from a terminal and fails on
 * double-click. Look in the places Node actually installs itself.
 */
const LAUNCHER = `#!/bin/sh
# Estimate Builder — launcher

HERE=$(cd "$(dirname "$0")" && pwd)
APPDIR=$(cd "$HERE/../Resources/app" && pwd)

DATA="$HOME/Library/Application Support/${APP_NAME}"
mkdir -p "$DATA"
export ESTIMATE_DATA_DIR="$DATA"

find_node() {
  # A copy inside the bundle wins, if one was ever placed there.
  [ -x "$HERE/../Resources/node" ] && { echo "$HERE/../Resources/node"; return; }
  for c in \\
    /opt/homebrew/bin/node \\
    /usr/local/bin/node \\
    /usr/bin/node \\
    /opt/local/bin/node
  do
    [ -x "$c" ] && { echo "$c"; return; }
  done
  # nvm / fnm / volta, newest version first
  for base in "$HOME/.nvm/versions/node" "$HOME/.fnm/node-versions" "$HOME/.volta/tools/image/node"; do
    [ -d "$base" ] || continue
    for d in $(ls -1r "$base" 2>/dev/null); do
      [ -x "$base/$d/bin/node" ] && { echo "$base/$d/bin/node"; return; }
      [ -x "$base/$d/installation/bin/node" ] && { echo "$base/$d/installation/bin/node"; return; }
    done
  done
  command -v node 2>/dev/null
}

NODE=$(find_node)

if [ -z "$NODE" ]; then
  osascript -e 'display dialog "Estimate Builder needs Node.js, which does not appear to be installed on this Mac.\\n\\nInstall it from nodejs.org (the LTS version), then open Estimate Builder again." with title "Estimate Builder" buttons {"Open nodejs.org", "Cancel"} default button 1 with icon caution' \\
    -e 'if button returned of result is "Open nodejs.org" then do shell script "open https://nodejs.org/"' \\
    >/dev/null 2>&1
  exit 1
fi

# Keep a log so a failed start leaves something to read.
LOG="$DATA/last-run.log"
cd "$APPDIR" || exit 1
exec "$NODE" "$APPDIR/server.js" 2>&1 | tee "$LOG"
`;

/**
 * Windows launcher. It prefers the Node runtime that Setup.bat places in
 * `runtime\node`, so the folder works on a PC with nothing installed, and
 * falls back to an already-installed Node otherwise.
 */
const WINDOWS_LAUNCHER = [
  '@echo off',
  'rem Estimate Builder - double-click to start. Close this window to quit.',
  'setlocal EnableExtensions',
  'cd /d "%~dp0"',
  '',
  'set "APPDIR=%~dp0app"',
  'set "ESTIMATE_DATA_DIR=%LOCALAPPDATA%\\Estimate Builder"',
  'if not exist "%ESTIMATE_DATA_DIR%" mkdir "%ESTIMATE_DATA_DIR%"',
  '',
  'if not exist "%APPDIR%\\server.js" (',
  '  echo   Could not find the application files in "%APPDIR%".',
  '  echo   Keep this file in the Estimate Builder folder.',
  '  pause',
  '  exit /b 1',
  ')',
  '',
  'set "NODEEXE="',
  'if exist "%~dp0runtime\\node\\node.exe" set "NODEEXE=%~dp0runtime\\node\\node.exe"',
  'if not defined NODEEXE where node.exe >nul 2>nul && set "NODEEXE=node.exe"',
  'if not defined NODEEXE if exist "%ProgramFiles%\\nodejs\\node.exe" set "NODEEXE=%ProgramFiles%\\nodejs\\node.exe"',
  '',
  'if not defined NODEEXE (',
  '  echo.',
  '  echo   Node.js was not found.',
  '  echo   Run "windows\\Setup.bat" once to set everything up automatically,',
  '  echo   or install Node.js yourself from https://nodejs.org/',
  '  echo.',
  '  pause',
  '  exit /b 1',
  ')',
  '',
  'cd /d "%APPDIR%"',
  '"%NODEEXE%" server.js',
  'pause',
  'endlocal',
  '',
].join('\r\n');

const PLIST = `<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>CFBundleName</key><string>${APP_NAME}</string>
  <key>CFBundleDisplayName</key><string>${APP_NAME}</string>
  <key>CFBundleIdentifier</key><string>com.creativeeventorganizers.estimatebuilder</string>
  <key>CFBundleVersion</key><string>1.0.0</string>
  <key>CFBundleShortVersionString</key><string>1.0</string>
  <key>CFBundlePackageType</key><string>APPL</string>
  <key>CFBundleExecutable</key><string>EstimateBuilder</string>
  <key>CFBundleIconFile</key><string>icon</string>
  <key>LSMinimumSystemVersion</key><string>11.0</string>
  <key>NSHighResolutionCapable</key><true/>
</dict>
</plist>
`;

/** Build an .icns from the CEO mark on the letterhead, if the tools are there. */
function makeIcon() {
  const source = path.join(ROOT, 'public', 'assets', 'letterhead.jpg');
  if (!fs.existsSync(source)) return false;
  const tmp = path.join(DIST, '_icon');
  const iconset = path.join(tmp, 'icon.iconset');
  try {
    fs.mkdirSync(iconset, { recursive: true });
    // The logo sits at the right-hand end of the 2480x282 banner. Crop just
    // short of full height to leave the letterhead's red rule out of it.
    const crop = path.join(tmp, 'mark.png');
    // `-s format png` matters: without it sips writes JPEG data into a .png
    // name and iconutil then refuses the whole set.
    execFileSync('sips', ['-s', 'format', 'png', '-c', '262', '282',
      '--cropOffset', '0', '2150', source, '--out', crop], { stdio: 'ignore' });
    execFileSync('sips', ['-s', 'format', 'png', '-p', '350', '350',
      '--padColor', 'FFFFFF', crop, '--out', crop], { stdio: 'ignore' });
    // Only the sizes iconutil accepts — it rejects the whole set otherwise.
    for (const size of [16, 32, 128, 256, 512]) {
      execFileSync('sips', ['-s', 'format', 'png', '-z', String(size), String(size), crop,
        '--out', path.join(iconset, 'icon_' + size + 'x' + size + '.png')], { stdio: 'ignore' });
      execFileSync('sips', ['-s', 'format', 'png', '-z', String(size * 2), String(size * 2), crop,
        '--out', path.join(iconset, 'icon_' + size + 'x' + size + '@2x.png')], { stdio: 'ignore' });
    }
    execFileSync('iconutil', ['-c', 'icns', iconset, '-o', path.join(RES, 'icon.icns')],
      { stdio: 'ignore' });
    rmrf(tmp);
    return true;
  } catch (_) {
    rmrf(tmp);
    return false;
  }
}

// --- build ---------------------------------------------------------------

function build() {
  rmrf(DIST);
  fs.mkdirSync(PAYLOAD, { recursive: true });
  fs.mkdirSync(MACOS, { recursive: true });

  for (const name of INCLUDE) {
    const src = path.join(ROOT, name);
    if (!fs.existsSync(src)) throw new Error('Missing ' + name + ' — run this from the project folder.');
    copy(src, path.join(PAYLOAD, name));
  }
  // The starter inventory ships as a seed; real data lives in Application Support.
  fs.mkdirSync(path.join(PAYLOAD, 'data'), { recursive: true });
  const seed = path.join(ROOT, 'data', 'inventory.json');
  if (fs.existsSync(seed)) fs.copyFileSync(seed, path.join(PAYLOAD, 'data', 'inventory.json'));

  fs.writeFileSync(path.join(CONTENTS, 'Info.plist'), PLIST);
  fs.writeFileSync(path.join(CONTENTS, 'PkgInfo'), 'APPL????');
  const exe = path.join(MACOS, 'EstimateBuilder');
  fs.writeFileSync(exe, LAUNCHER);
  fs.chmodSync(exe, 0o755);

  const icon = makeIcon();

  // A plain double-clickable script, for anyone who prefers it to the bundle.
  // It resolves the app beside itself rather than by absolute path, so it keeps
  // working wherever the folder is unzipped.
  const command = path.join(DIST, APP_NAME + '.command');
  fs.writeFileSync(command,
    '#!/bin/sh\n' +
    '# Estimate Builder — double-click to start, close this window to quit.\n' +
    'DIR=$(cd "$(dirname "$0")" && pwd)\n' +
    'exec "$DIR/' + APP_NAME + '.app/Contents/MacOS/EstimateBuilder"\n');
  fs.chmodSync(command, 0o755);

  fs.writeFileSync(path.join(DIST, APP_NAME + '.bat'), WINDOWS_LAUNCHER);

  // macOS quarantines anything it thinks came from the internet; this bundle
  // was built locally, so clear the flag if the tool is present.
  try { execFileSync('xattr', ['-cr', APP], { stdio: 'ignore' }); } catch (_) {}

  const zip = makeZip();

  const mb = (dirSize(APP) / 1024 / 1024).toFixed(1);
  console.log('\n  Built  dist/' + APP_NAME + '.app   (' + mb + ' MB)' +
    (icon ? '' : '   [no icon — sips/iconutil unavailable]'));
  console.log('  Also   dist/' + APP_NAME + '.command   and   dist/' + APP_NAME + '.bat');
  if (zip) {
    console.log('\n  Zipped dist/' + APP_NAME + '.zip   (' + zip + ' MB)');
    console.log('         — the app, the Windows launcher, a read-me, and the source.');
  }
  console.log('\n  Double-click the .app to start. Data is kept in');
  console.log('  ~/Library/Application Support/' + APP_NAME + '\n');
}

// --- one zip with everything ---------------------------------------------

const READ_ME = `Estimate Builder
Creative Event Organizers


WINDOWS
-------
Open the "windows" folder and double-click  Setup.bat

That does everything: it fetches Node.js if the PC doesn't have it (no
administrator rights needed, nothing installed into Windows), puts a shortcut
on your Desktop, and starts the app.

After that, start it any time from the Desktop shortcut, or by double-clicking
"${APP_NAME}.bat" in this folder.

Want a real .exe? Open the "windows" folder and double-click "Build EXE.bat".
It produces build\\${APP_NAME}\\${APP_NAME}.exe together with its own copy of
the Node runtime, so that folder runs on a PC with nothing installed at all.


macOS
-----
Double-click  ${APP_NAME}.app

If macOS says the app "cannot be opened because it is from an unidentified
developer", right-click it, choose Open, and confirm. Once only. That message
means the app isn't signed with a paid Apple developer certificate, not that
anything is wrong with it.

macOS needs Node.js present. Most Macs used for development already have it;
if not, the app offers to open nodejs.org.


USING IT
--------
The app opens in your web browser. Leave the app (or the black window on
Windows) running while you work — closing it quits the estimate builder.


YOUR DATA
---------
Estimates, customers, vendors, inventory, accounts and payments are kept in:

  Windows  %LOCALAPPDATA%\\${APP_NAME}
  macOS    ~/Library/Application Support/${APP_NAME}

Plain JSON files. Back them up by copying that folder. Replacing this app
never touches them.


WHAT'S IN HERE
--------------
  ${APP_NAME}.app       macOS application
  ${APP_NAME}.command   macOS, plain script alternative
  ${APP_NAME}.bat       Windows launcher (after Setup)
  app\\                  the application, and its source
  windows\\              Setup.bat and Build EXE.bat

"app" is both the running application and the full source. Inside it,
"node build.js" rebuilds this whole package. Documentation: app\\README.md
`;


/**
 * Package the lot into a single archive.
 *
 * `zip -X` rather than `ditto`: ditto writes AppleDouble "._" sidecars for
 * anything carrying extended attributes, which are noise on macOS and visible
 * clutter when the archive is opened on Windows. `-X` leaves them out, and the
 * Unix permission bits — the executable flags that make the app launch — are
 * still carried in the standard zip fields. The bundle contains no symlinks, so
 * nothing is lost by not using ditto.
 */
function makeZip() {
  const stage = path.join(DIST, '_stage');
  const folder = path.join(stage, APP_NAME);
  const zipPath = path.join(DIST, APP_NAME + '.zip');
  rmrf(stage);
  fs.mkdirSync(folder, { recursive: true });

  copy(APP, path.join(folder, APP_NAME + '.app'));
  fs.copyFileSync(path.join(DIST, APP_NAME + '.bat'), path.join(folder, APP_NAME + '.bat'));
  fs.copyFileSync(path.join(DIST, APP_NAME + '.command'), path.join(folder, APP_NAME + '.command'));
  fs.chmodSync(path.join(folder, APP_NAME + '.command'), 0o755);
  fs.chmodSync(path.join(folder, APP_NAME + '.app', 'Contents', 'MacOS', 'EstimateBuilder'), 0o755);
  fs.writeFileSync(path.join(folder, 'Read me first.txt'), READ_ME);

  // The application itself, at the top level. Windows runs it directly from
  // here, and it doubles as the source: `node build.js` inside it rebuilds
  // everything. `samples` is left out on purpose — those are real client
  // estimates, and an archive like this gets passed on.
  const src = path.join(folder, 'app');
  fs.mkdirSync(src, { recursive: true });
  for (const name of ['server.js', 'build.js', 'package.json', 'README.md', 'lib', 'public', 'template', 'scripts']) {
    const from = path.join(ROOT, name);
    if (fs.existsSync(from)) copy(from, path.join(src, name));
  }
  fs.mkdirSync(path.join(src, 'data'), { recursive: true });
  const seed = path.join(ROOT, 'data', 'inventory.json');
  if (fs.existsSync(seed)) fs.copyFileSync(seed, path.join(src, 'data', 'inventory.json'));

  // The Windows setup and .exe scripts.
  const win = path.join(ROOT, 'windows');
  if (fs.existsSync(win)) copy(win, path.join(folder, 'windows'));

  try {
    fs.rmSync(zipPath, { force: true });
    try { execFileSync('xattr', ['-cr', folder], { stdio: 'ignore' }); } catch (_) {}
    // Zipped from inside `stage` so the archive holds one tidy top-level folder.
    execFileSync('zip', ['-r', '-X', '-q', zipPath, APP_NAME],
      { cwd: stage, stdio: 'ignore' });
  } catch (_) {
    rmrf(stage);
    console.log('\n  (could not create the .zip — `zip` is unavailable)');
    return null;
  }
  rmrf(stage);
  return (fs.statSync(zipPath).size / 1024 / 1024).toFixed(1);
}

build();
