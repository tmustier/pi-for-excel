# pi-for-excel-python-bridge

Local HTTPS Python / LibreOffice bridge helper for Pi for Excel.

## Usage

```bash
npx pi-for-excel-python-bridge
```

This command:

1. Ensures `mkcert` exists (installs via Homebrew on macOS if missing)
2. Creates certificates in `~/.pi-for-excel/certs/` when needed
3. Starts the bridge at `https://localhost:3340`
4. Runs in real local execution mode by default

Real mode requires `python3` on `PATH`. LibreOffice (`soffice` / `libreoffice`) is optional for Python execution but required for `libreoffice_convert`.

Optional assisted install (macOS/Homebrew):

```bash
npx pi-for-excel-python-bridge --install-missing
```

This installs missing `python3` and/or LibreOffice before starting the bridge.

To force safe simulated mode:

```bash
PYTHON_BRIDGE_MODE=stub npx pi-for-excel-python-bridge
```

Then in Pi for Excel:

1. The default Python bridge URL is already `https://localhost:3340`
2. (Optional) set `/experimental python-bridge-url <url>` to use a non-default URL
3. (Optional) run `/experimental python-bridge-token <token>` if you set `PYTHON_BRIDGE_TOKEN`

## Publishing (maintainers)

Package source lives in `pkg/python-bridge/`.

Before packing/publishing, `prepack` copies runtime files from repo root:

- `scripts/python-bridge-server.mjs`

Release by bumping `version` in `pkg/python-bridge/package.json`, merging to `main`, then pushing the tag `python-bridge/v<version>` from that commit. [`publish-helpers.yml`](../../.github/workflows/publish-helpers.yml) runs `prepack` and publishes through npm trusted publishing, with provenance; npm refuses tokens for this package.
