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
and the paired mock host. It does **not** launch WPS or Office.

To test the exact artifact on another machine, copy `humoumou-livedocument-0.1.2-next.1.tgz`
and run:

```sh
npm install -g ./humoumou-livedocument-0.1.2-next.1.tgz
livedoc --version
livedoc start
livedoc wps install --dry-run
```

Follow [WPS setup](WPS.md) or [Office setup](OFFICE.md). Use a saved throwaway
document. Verify pairing, target discovery, read, one approved test write, and
readback. Try rejection and switching to another saved document before approving;
neither should run the script. Record OS, host build and the exact observed
result. Stop the runtime and uninstall test registrations when finished.

This branch does not configure or perform publishing. npm publication is a separate maintainer action. Do not commit npm credentials.
