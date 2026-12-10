# Build, test, and publish the npm preview

Node.js 20 or later. Run from the repository root:

```sh
npm run check
npm test
npm run test:package
npm pack
```

The package smoke test installs a fresh tarball offline, exercises the installed
`livedoc` shim, runtime and served assets, WPS installer in a temporary directory,
and the paired mock host. It does **not** launch WPS or Office.

To test the exact artifact on another machine, copy `humoumou-livedocument-0.1.1.tgz`
and run:

```sh
npm install -g ./humoumou-livedocument-0.1.1.tgz
livedoc --version
livedoc start
livedoc wps install --dry-run
```

Follow [WPS setup](WPS.md) or [Office setup](OFFICE.md). Use a saved throwaway
document. Verify pairing, target discovery, read, one approved test write, and
readback. Try rejection and switching to another saved document before approving;
neither should run the script. Record OS, host build and the exact observed
result. Stop the runtime and uninstall test registrations when finished.

Use the reviewed release workflow to publish the tested tarball as
`@humoumou/livedocument` with public access. The workflow retains package
integrity and checks the exact bytes and a clean install from the public npm
registry. Never commit npm credentials.

```sh
npm view @humoumou/livedocument@0.1.1 version dist.integrity --registry=https://registry.npmjs.org
npm install -g @humoumou/livedocument@0.1.1 --registry=https://registry.npmjs.org
livedoc --version
```
