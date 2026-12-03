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

To test the exact artifact on another machine, copy `livedocument-0.1.1.tgz`
and run:

```sh
npm install -g ./livedocument-0.1.1.tgz
livedoc --version
livedoc start
livedoc wps install --dry-run
```

Follow [WPS setup](WPS.md) or [Office setup](OFFICE.md). Use a saved throwaway
document. Verify pairing, target discovery, read, one approved test write, and
readback. Try rejection and switching to another saved document before approving;
neither should run the script. Record OS, host build and the exact observed
result. Stop the runtime and uninstall test registrations when finished.

For initial publication, sign in locally with the npm account that should own the
public package, and use npm's two-factor prompt. Publish the tested tarball, not a
different rebuild:

```sh
npm login --registry=https://registry.npmjs.org
npm publish ./livedocument-0.1.1.tgz --access public --registry=https://registry.npmjs.org
npm view livedocument@0.1.1 version dist.integrity --registry=https://registry.npmjs.org
```

After verifying the registry metadata, install the exact version on a fresh
machine: `npm install -g livedocument@0.1.1`. Do not store npm credentials in
the repository. See [npm publishing authentication](https://docs.npmjs.com/requiring-2fa-for-package-publishing-and-settings-modification/).
