# Granola Backup

Backs up your [Granola](https://www.granola.ai) meeting notes to a folder on your Mac as Word documents.

This is an unofficial, personal project. It is not made or supported by Granola. It connects through Granola's official MCP server.

## Requirements

- macOS (the sign-in is stored in the macOS Keychain)
- Python 3.9 or later; the system Python works, and there are no packages to install
- A Granola account

## Usage

Sign in once. This opens your browser, where you approve a code:

```sh
python3 backup.py --login
```

Then run a backup:

```sh
python3 backup.py
```

By default, notes are saved to `~/Library/CloudStorage/OneDrive-Personal/Documents/Granola Backup`. To save them somewhere else:

```sh
python3 backup.py --dest ~/Documents/GranolaBackup
```

To change the default, edit `DEFAULT_DEST` in `backup.py`.

## What gets saved

```
Granola Backup/
├── 2026/
│   └── 09/
│       ├── 2026-09-09 1546 Weekly planning.docx
│       ├── 2026-09-09 1546 Weekly planning (transcript).docx
│       └── 2026-09-09 1546 Weekly planning (photo 1).jpg
└── _raw/
    └── <meeting id>.xml
```

- **Notes:** one Word document per meeting, with the date, participants and a link back to Granola.
- **Transcripts:** the full transcript in a separate document, if your Granola plan makes transcripts available. Otherwise they are skipped.
- **Photos:** photos and screenshots attached to a meeting, saved beside its notes.
- **Raw data:** the text Granola returned for each meeting, in `_raw/`.

Only meetings that Granola returns for your account and plan are backed up.

Notes deleted in Granola stay in the backup. If a note changes in Granola, its file is **overwritten**, including any edits you made to the backup copy. Use a destination with version history, such as OneDrive, if you want to keep earlier versions.

## Credentials and privacy

- Sign-in uses OAuth, so the script never sees your password.
- The refresh token is stored in your login Keychain under `granola-backup`. Access tokens are kept only in memory.
- `state.json` contains meeting titles and dates. It and `logs/` are excluded by `.gitignore`; don't publish them.

To remove the saved sign-in from your Mac:

```sh
security delete-generic-password -s granola-backup -a oauth
```

## Running it on a schedule (optional)

`launcher/` builds a small background app that runs `backup.py`. macOS can then give Full Disk Access to that app alone, rather than to Python as a whole.

1. Build the app, which needs Apple's Command Line Tools (`xcode-select --install`):

   ```sh
   ./launcher/build.sh
   ```

   The app runs the `backup.py` in this folder. If you move the folder, build the app again.

2. In System Settings > Privacy & Security > Full Disk Access, add `~/Applications/Granola Backup.app`.
3. Create a LaunchAgent in `~/Library/LaunchAgents/` that runs this file at the time you want:

   ```
   ~/Applications/Granola Backup.app/Contents/MacOS/granola-backup
   ```

   Use the full path in the LaunchAgent, because `~` is not expanded there.

Run `--login` before the first scheduled backup. The app always uses the default destination. Rebuilding it means granting Full Disk Access again; editing `backup.py` does not.

## Files

| File | Purpose |
|---|---|
| `backup.py` | Signs in, fetches meetings and writes the backup |
| `docx_writer.py` | Minimal Word document writer |
| `launcher/` | Optional app for scheduled runs |
