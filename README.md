# INSS Snelskakelaar

A small, **100% in-browser** tool that converts the columns of an Excel sheet
into a semicolon-delimited text file (one row per line) — with a built-in
**spot-check** to confirm the output is correct.

No server, no install, no upload. Files are read on your device and the only
thing persisted is your option preferences (in the browser's local storage).

## Run it

Just open **`index.html`** in a browser (double-click it). That's it.

> Tip: the **Copy** button needs a secure context, so on a few browsers it may
> be blocked on `file://` pages. **Download .txt** always works. If you prefer,
> serve the folder with any static server (e.g. `python3 -m http.server`).

## Run with Docker

The app is static, so the image is just nginx serving the files.

```bash
# first time
git clone https://github.com/sethnyx-za/Snelskakelaar.git
cd Snelskakelaar
docker compose up -d --build      # -> http://localhost:8080

# to update later
git pull
docker compose up -d --build      # rebuilds with the latest files
```

### Custom port

The host port is set by the `HOST_PORT` variable (default `8080`):

```bash
HOST_PORT=9000 docker compose up -d --build   # -> http://localhost:9000
# or copy .env.example to .env and set it there
```

Or without compose:

```bash
docker build -t snelskakelaar .
docker run -d --restart unless-stopped -p 9000:80 --name snelskakelaar snelskakelaar
```

### Run in Portainer (Git stack — pull-to-update)

1. **Stacks → Add stack**, name it `snelskakelaar`.
2. Build method: **Repository**.
3. Repository URL: `https://github.com/sethnyx-za/Snelskakelaar`
4. Repository reference: `refs/heads/main`
5. Compose path: `docker-compose.yml`
6. Under **Environment variables**, add `HOST_PORT` = your chosen port (e.g. `9000`).
7. (Optional) Enable **Automatic updates** (poll the repo or use the webhook)
   so Portainer re-pulls and redeploys whenever you push.
8. **Deploy the stack.** Open `http://<host-ip>:<HOST_PORT>`.

To update later: push to GitHub, then in Portainer open the stack and click
**Pull and redeploy** (enable *re-pull image / rebuild*), or let automatic
updates do it.

> Portainer builds the image from the `Dockerfile` in the repo, so the build
> step happens on your Portainer host — no separate registry needed.

> Served over `http://localhost`, the **Copy** button works (localhost is a
> secure context), unlike opening the raw `index.html` via `file://`.

> Note: `Examples/` (real data) is git-ignored and excluded from the image —
> only the synthetic `samples/` ship.

## How it works

1. **Convert** — drop an `.xlsx` / `.xls` / `.csv`. Pick the sheet and options,
   then Copy or Download the result.
2. **Spot Check** — review the parsed grid against the generated lines, and
   optionally drop your *expected* output file to get a line-by-line diff.

## Output format (defaults, tuned to the INSS sample)

| Option | Default | Notes |
| ------ | ------- | ----- |
| Column separator | `;` | fixed |
| Header row | **included** | toggle in Options |
| Trailing `;` after last column | **on** | toggle in Options |
| Line ending | **CRLF** | switch to LF in Options |
| In-cell `;`, tab or line break | **replaced with a space** | so the column count can never break; every change is listed in the spot-check |
| Whitespace | trimmed & collapsed | runs of spaces become one |

These defaults reproduce the format in `Examples/Output.txt` exactly (the only
difference being stray trailing tabs in that reference file, which the
spot-check's *"Ignore trailing spaces/tabs"* option absorbs).

## Spot-check flags

- **Cells cleaned** — any cell that contained a `;`, tab or line break (shown
  with before/after).
- **Stray columns** — a row with data *beyond* the header's column count.
- **Blank rows** — rows that would emit an empty line.
- **Expected-file diff** — exact mismatches vs. a known-good output, with line
  numbers and expected-vs-got.

## Files

```
index.html      page shell + sidebar (ProcureTrack theme)
styles.css      design tokens (same palette/spacing as THEME-SCOPE.md)
convert.js      pure conversion + comparison logic (unit-tested)
app.js          UI controller (no framework, no build step)
vendor/         SheetJS (xlsx) — bundled locally for offline use
samples/        demo input + expected output
Examples/       your real Input.xlsx / Output.txt
```
