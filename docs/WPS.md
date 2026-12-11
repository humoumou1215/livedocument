# WPS host setup (engineering preview)

Windows WPS 表格一次授权请见 [本机 Agent 模式](WPS-LOCAL-AGENT.md)。下方是仍支持的旧手动配对模式。

1. Install Node.js 20+, run `livedoc start`; browse to `http://127.0.0.1:18765/wps-addon/` to verify the runtime serves the WPS add-in assets.
2. The development add-in is exposed at `http://127.0.0.1:18765/wps-addon/` (or the matching HTTPS URL when TLS is enabled). The sample `ribbon.xml` adds a **Live Document → Connect CLI** ribbon control, and `main.js` opens the `/bridge/wps.html` task pane.
3. Run `livedoc wps install --dry-run` to inspect the proposed configuration, then `livedoc wps install` to register the three add-in contexts in the platform’s `publish.xml`. Existing configurations are preserved, and the original file is backed up. **Close and restart WPS**. Run `livedoc wps uninstall` to remove only Live Document registrations. This is best-effort WPS deployment, not a verified signed installer. Different WPS builds support different installation modes. The legacy `jsplugins.xml` mode is restricted on newer builds; prefer `publish.xml` where available.
4. In WPS, open a saved disposable test document and click **Connect CLI**. In the terminal run `livedoc pair`, enter the returned code in the WPS task pane, and click Connect.
5. Run `livedoc targets`, then a simple read: `livedoc exec --target TARGET --code 'return Application.Selection.Address()'` (spreadsheet only). Approve the displayed script in the pane before its timeout.

If the ribbon does not appear, use the WPS add-in debugger and verify the main.js/ribbon.xml resources. If the panel reports `Application unavailable`, it was not opened in a supported WPS add-in execution context. **The WPS installation and real host execution path have not been verified on WPS desktop in CI**. Older WPS 2016 JS add-in browser environments may lack the ESM/async/fetch features this preview uses.

Official documentation:
- https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/wps-integration-mode/wps-addin-development/wps-addin-development-instructions
- https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/Application/obj

## Interpreting install dry-run output

`registration.status` distinguishes `missing`, `needs-update`, and `up-to-date` for managed entries; `registration.entries` shows the per-entry status and changed attribute names. The existing `changed` flag still reports byte-level differences, including formatting. Dry-run does not write XML. The optional `preview` shows managed entries only, redacts all URLs, and is not installable XML.
