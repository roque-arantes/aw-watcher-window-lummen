aw-watcher-window
=================

Cross-platform window-Watcher for Linux (X11), macOS, Windows.

[![Build Status](https://travis-ci.org/ActivityWatch/aw-watcher-window.svg?branch=master)](https://travis-ci.org/ActivityWatch/aw-watcher-window)

## How to install

To install the pre-built application, go to https://activitywatch.net/downloads/

To build your own packaged application, run `make package`

To install the latest git version directly from github without cloning, run
`pip install git+https://github.com/ActivityWatch/aw-watcher-window.git`

To install from a cloned version, cd into the directory and run
`poetry install` to install inside an virtualenv. You can run the binary via `aw-watcher-window`.

If you want to install it system-wide it can be installed with `pip install .`, but that has the issue
that it might not get the exact version of the dependencies due to not reading the poetry.lock file.

## Usage

In order for this watcher to be available in the UI, you'll need to have a Away From Computer (afk) watcher running alongside it.

### Excel metadata on Windows

When the active application is Microsoft Excel, the Windows watcher also
records the active workbook, worksheet, and cell address when Excel exposes
them through its automation interface. It does not read or store cell
contents, and it does not start Excel if no running Excel instance is
available. These fields are `workbook`, `worksheet`, and `cell` in the
window event data.

### Generic window metadata on Windows

For every active Windows application, the watcher also records non-content
metadata such as the executable path, process and thread IDs, window handle,
window class, visibility, minimized/maximized state, window rectangle, and
monitor/work-area geometry. It does not inspect controls, documents, text
fields, clipboard contents, or keystrokes.

### UI Automation metadata on Windows

The watcher also adds a bounded `ui_automation` snapshot for the active
window. Each element includes UI Automation properties such as control type,
name, automation ID, framework ID, process/window handles, state, and
bounding rectangle. The snapshot is limited to 250 elements and six levels of
depth so that large applications do not block the watcher.

By default the snapshot does not read editable field values, clipboard data,
passwords, or keyboard input. Values can be enabled only for explicitly
allowed applications and control names in the user's configuration:

```toml
[aw-watcher-window.ui_automation]
enabled = true
read_allowed_values = true
allowed_apps = ["spotify.exe"]
allowed_control_names = ["Search"]
max_depth = 6
max_elements = 250
max_value_length = 500
```

Password controls are always excluded. Applications can expose incomplete or
no UI Automation information; this is expected for canvas-based, protected,
or custom-drawn interfaces. The feature requires `pywinauto` on Windows.

### Spotify metadata on Windows

When the active process is `Spotify.exe`, the watcher additionally reads the
text and edit controls that Spotify exposes through UI Automation. The data is
stored under `spotify.visible_text` and `spotify.editable_fields`; editable
field values can include the current Spotify search query. Spotify control
class names are intentionally omitted from this integration to keep event
data smaller. This integration does not use Windows Media Session, keyboard
hooks, or clipboard access.

Spotify's UI Automation tree is not a stable public API, so the exact track,
artist, album, and search controls depend on the Spotify version and may be
missing or represented differently. Values are limited to 500 characters per
control and 250 controls per snapshot.

### Note to macOS users

To log current window title the terminal needs access to macOS accessibility API.
This can be enabled in `System Preferences > Security & Privacy > Accessibility`, then add the Terminal to this list. If this is not enabled the watcher can only log current application, and not window title.
