import {startLocalWps} from './wps-local.js';

const install = window.location.pathname.match(/^\/wps-addon\/local\/([a-f0-9]{64})\//);
if (install) {
  let attempts = 0;
  function tryStartup() {
    const app = window.Application || window.wps;
    try {
      if (app?.Workbooks) {
        void startLocalWps(app, install[1]);
        return;
      }
    } catch {
      // The host may not have finished injecting its native API.
    }
    if (++attempts < 30) setTimeout(tryStartup, 500);
  }
  tryStartup();
}
