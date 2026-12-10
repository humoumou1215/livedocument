# Security model / unresolved risks

**Treat every Microsoft Office paired `exec` as arbitrary code execution in an Office add-in webview.** There is no read-only classifier, JS sandbox or undo guarantee. The shipped pane shows the exact script and requires approval for each execution, including reads. It also rechecks the paired saved path/URL before running. This is not a guarantee after a script starts or if a different file occupies the same path. Any CLI process holding the local runtime state token can read/alter document content using APIs available to the paired add-in. A malicious script could also use network APIs exposed to that webview. Only pair and execute on a trusted personal machine.

Controls implemented: localhost-only bind; Host/Origin validation to reduce DNS rebinding/cross-origin attacks; CLI bearer held in a user-private state file (POSIX permissions only); one-time short-lived Office pairing; failed-pair throttling; per-target random bearer; bounded request/code/result sizes; FIFO execution; target expiry; disconnect on execution timeout.

These are **not** a sandbox. Particularly on Windows, default ACLs of the user's profile directory govern access to the token file and must be checked; 0600 on Windows isn't a full ACL guarantee. Do not expose the runtime via port forwarding, reverse proxy or public interface. Do not commit `.livedocument/runtime.json`, tokens, or TLS keys. Avoid executing downloaded code, unreviewed Agent-generated scripts or untrusted content.

If an execution times out, the host can still complete its changes. Reopen/re-pair and inspect state before any retry. On failure, do not assume idempotence or rollback.

WPS Spreadsheets has no raw `exec` or pairing path. The local Windows or macOS user explicitly authorizes the runtime to operate on open spreadsheets. A script selects one workbook and receives only the bounded workbook operations described in [WPS setup](WPS-LOCAL-AGENT.md). The local installation key is not displayed by status or dry-run, and revoke invalidates subsequent operations. Protect the account’s state and WPS configuration; do not share them.
