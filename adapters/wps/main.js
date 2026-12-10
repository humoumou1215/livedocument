// WPS loads main.js through its generated index.html. Keep the add-in itself tiny.
function LiveDocumentConnect() {
  var base=(window.location && window.location.origin && /^https?:/.test(window.location.origin))
    ? window.location.origin : 'http://127.0.0.1:18765';
  var pane=Application.CreateTaskPane(base+'/bridge/wps.html','Live Document');
  if(!pane) { Application.alert('Live Document: start the local runtime first (livedoc start).');return; }
  pane.Visible=true;
}

// The installed add-in loads this background page at WPS startup. No document
// or task pane is required for subsequent bounded workbook operations.
function LiveDocumentStartup() {
  var app=window.Application || window.wps;
  var match=window.location.pathname.match(/^\/wps-addon\/local\/([a-f0-9]{64})\//);
  if(!app||!match)return;
  import('/bridge/wps-local.js').then(function (mod) {
    return mod.startLocalWps(app,match[1]);
  }).catch(function (error) { console.error('Live Document background bridge',error); });
}
if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',LiveDocumentStartup,{once:true});
else LiveDocumentStartup();
