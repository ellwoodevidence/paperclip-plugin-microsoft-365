# Microsoft 365 for Paperclip (Ellwood)

A [Paperclip](https://github.com/paperclipai/paperclip) plugin for Ellwood Evidence. It gives
Paperclip two connectors for Ellwood's internal Microsoft 365 MCP server
([ellwoodevidence/ms-365-mcp-server](https://github.com/ellwoodevidence/ms-365-mcp-server)),
signed in through Ellwood's Entra app, and a **Microsoft 365** page (also a dashboard widget)
that shows where each one is set up.

## Connectors

- **Microsoft 365 – company account:** one shared sign-in, the Microsoft 365 service account. Every
  agent the connection is installed on reads as that account and sends Teams chat and channel
  messages as it. It asks Entra for the read scopes plus the Teams ones, which Entra grants only to
  the service account (a per-user delegated permission grant).
- **Microsoft 365 – per person:** each person signs in with their own account. An agent working
  for someone reads only what that person's account can read; for someone who hasn't signed in,
  it gets nothing (the connection keeps no shared sign-in; see paperclip-org ADR-0024). Read
  scopes only.

A connector a plugin provides is a gallery method, so Paperclip sends Entra neither its forced
`prompt=consent` nor an RFC 8707 `resource`, and non-admin accounts sign in under the tenant's admin
consent. The connections themselves are created by the paperclip-org reconciler
(`tool_connections` in the company spec), not from the gallery.

## The Microsoft 365 page

`/<company prefix>/microsoft-365`, and a dashboard widget. For each connection:

- **My account:** connect, reconnect or disconnect your own sign-in (Paperclip's
  `start-authorization` for yourself; never the connection page's "Sign in", which is an
  organization sign-in).
- **Company account:** its sign-in state, and for administrators a link to the connection's page,
  where they make the first sign-in as the service account. Once set up, administrators get "Sign
  in again as the service account" (Paperclip's organization sign-in, `POST
  /tools/oauth/:id/start`), which the connection's page doesn't offer: Microsoft's account picker
  opens with the service account filled in, and the shared grant's credentials change only when that
  sign-in completes.
- What each connection is, where it is managed (the paperclip-org spec, from the connection's
  `config.managedBy`, or by hand), the agents it is installed on, its tools and its server.

The page only reads and calls Paperclip's board API as the signed-in member; Paperclip decides
what they may do. It never sees a token.

## Build and release

```sh
npm ci --ignore-scripts
npm run build   # dist/: the worker bundled with the plugin SDK, the manifest and the UI
npm run check   # the manifest against Paperclip's schema; no runtime imports beyond Node built-ins
```

`dist/` has no runtime dependencies, so the plugin installs from a plain directory. A `v<version>`
tag (matching `package.json`) runs `.github/workflows/release.yml`: the checks, `npm pack`,
`SHA256SUMS`, `SHA512SUMS`, `integrity.txt` and a build provenance attestation:

```sh
gh attestation verify ellwoodevidence-paperclip-plugin-microsoft-365-<version>.tgz \
  --repo ellwoodevidence/paperclip-plugin-microsoft-365
```

## How Ellwood installs it

The release tarball goes through Artifact Keeper (scanned), never straight from GitHub. The core
repo stages it into a directory on Paperclip's data volume; an instance administrator installs it
once from that local path, and each upgrade replaces the files and runs Paperclip's plugin upgrade.

## Rules

- The repo is public: no secrets, no client data.
- Workflows use GitHub-owned actions pinned to full commit SHAs.
- Paperclip `2026.1214.0` or later.
