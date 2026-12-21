# pi-for-excel-proxy

Local HTTPS CORS proxy helper for Pi for Excel OAuth logins.

## Usage

```bash
npx pi-for-excel-proxy
```

This command:

1. Ensures `mkcert` exists (installs via Homebrew on macOS if missing)
2. Creates certificates in `~/.pi-for-excel/certs/` when needed
3. Starts the proxy at `https://localhost:3003`, or reuses an already-running healthy proxy on that URL
4. Picks a random free port only when 3003 is busy and no compatible default proxy is already running
5. Binds loopback-only callback listeners for ChatGPT, Anthropic, and Google OAuth only while a login is in progress, so supported logins can complete without copy/paste when possible and other apps keep those ports otherwise
6. Bridges authenticated ChatGPT Codex requests to the upstream WebSocket transport when Pi for Excel requests it (required for GPT-5.6 Luna in Office WebViews)

The bridge matches native Pi's upstream transport identity and UUIDv7 session semantics, and advertises `X-Pi-For-Excel-Codex-WebSocket-Bridge: 1` on `/healthz`. A pre-`0.2.5-pre` process is intentionally treated as outdated: stop it, then run the current package so Luna is not routed through the unsupported SSE path.

Then in Pi for Excel:

1. Open `/settings`
2. Enable **Proxy**
3. Set URL to the URL printed by the proxy (normally `https://localhost:3003`)
4. Run `/login`

## Publishing (maintainers)

Package source lives in `pkg/proxy/`.

Before packing/publishing, `prepack` copies runtime files from repo root:

- `scripts/codex-websocket-bridge.mjs`
- `scripts/cors-proxy-server.mjs`
- `scripts/proxy-target-policy.mjs`
- `scripts/proxy-client-policy.mjs`

Release by bumping `version` in `pkg/proxy/package.json`, merging to `main`, then pushing the tag `proxy/v<version>` from that commit. [`publish-helpers.yml`](../../.github/workflows/publish-helpers.yml) runs `prepack` and publishes through npm trusted publishing, with provenance; npm refuses tokens for this package.
