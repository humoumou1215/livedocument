# Runtime and protocol

The runtime exists independently of CLI processes. The CLI reads `runtime.json` (PID, port, HTTPS flag, 256-bit CLI token) from a user-private state directory. It makes authenticated requests only to `127.0.0.1`. Bridges load scripts from the runtime's own origin and acquire per-target 256-bit tokens. Office redeems a one-time code valid for 120 seconds. WPS Spreadsheets on Windows or macOS uses a platform-bound one-time, local-user-approved installation key instead. Stale WPS pairing requests are refused without consuming the Office code.

## Operations

- `GET /v1/status` — CLI bearer; process + health.
- `POST /v1/pair-code` — CLI bearer; creates temporary pairing code.
- `POST /v1/pair` — Office only; gives `targetId`, bridge bearer.
- `POST /v1/wps/local-attach` — same-origin WPS installation key; returns ephemeral target and bridge bearer.
- `POST /v1/wps/operation` — CLI bearer; scoped workbook operations for the selected trusted WPS target.
- `GET /v1/targets` — CLI bearer; ephemeral execution contexts.
- `POST /v1/execute` — CLI bearer; target, JS body, timeout; long-running HTTP response.
- `POST /v1/bridge/next` — bridge bearer; long-polls for one job.
- `POST /v1/bridge/result` — bridge bearer; completes exact job ID.
- `POST /v1/bridge/bye` — bridge bearer; unregisters target.
- `POST /v1/stop` — CLI bearer; graceful shutdown.

An origin-checked browser may access only the same-origin local runtime. All state-changing API routes require `application/json` content; unauthorized requests get an error. The master CLI bearer is never sent to an add-in page.

## Invariants

- Target IDs are ephemeral, unpredictable and distinct from document paths.
- Each target can have only **one active execution** at a time, with FIFO queued work.
- A job result must match the active job ID and the paired bridge bearer.
- A target that times out during execution is disconnected, because host JS cannot be force-stopped. Never replay an uncertain write.
- A target that stops polling expires after 45 seconds (pruned on CLI operations).
- No remote binding, no webhook, no Agent state, no MCP surface.

## Limitations / future hardening

The Microsoft Office bridge requires approval for each raw script. It checks the paired document kind and saved full path/URL before opening the approval and again before execution. The identity is kept in the pane, not sent to the runtime. This is a preflight check, not a file instance ID or a sandbox: a reopened document at the same path can look identical and trusted scripts can themselves switch documents. Remaining work includes real-host acceptance, trusted code signing, verified WPS host compatibility, TLS provisioning, and host-side cancellation.
