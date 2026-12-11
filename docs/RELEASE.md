# Build and test the npm preview

Node.js 20 or later. Run from the repository root:

```sh
npm ci --ignore-scripts
npm run check
npm test
npm run test:package
npm pack
```

The package smoke test installs a fresh tarball offline, exercises the installed
`livedoc` shim, runtime and served assets, WPS installer in a temporary directory,
and simulated one-time WPS authorization plus separate Office pairing. It does **not** launch WPS or Office.

To test the exact artifact on another machine, copy `humoumou-livedocument-0.1.2-next.1.tgz`
and run:

```sh
npm install -g ./humoumou-livedocument-0.1.2-next.1.tgz
livedoc --version
livedoc start
livedoc wps install --dry-run
```

For WPS, follow [WPS setup](WPS.md) on **both Windows and macOS**. Use two disposable workbooks with distinguishable contents; authorize once, verify targeted write/readback only changes the selected workbook, and verify revocation denies work. After closing/reopening a workbook or restarting the CLI runtime, rediscover targets and workbook IDs. Record host builds and whether automatic startup works without manual pairing. An earlier paired Mac test does not meet this gate. The cancellation follow-up in Issue #14 is separate.

For Microsoft Office, follow [Office setup](OFFICE.md); verify pairing, per-script approval, and read/write on a disposable saved document separately.

This branch does not configure or perform publishing. npm publication is a separate maintainer action. Do not commit npm credentials.
