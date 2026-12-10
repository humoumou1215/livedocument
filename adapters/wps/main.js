// WPS loads main.js through its generated index.html. Keep the add-in itself tiny.
function LiveDocumentConnect() {
  var base=(window.location && window.location.origin && /^https?:/.test(window.location.origin))
    ? window.location.origin : 'http://127.0.0.1:18765';
  var pane=Application.CreateTaskPane(base+'/bridge/wps.html','Live Document');
  if(!pane) { Application.alert('Live Document: start the local runtime first (livedoc start).');return; }
  pane.Visible=true;
}

// Keep the manual Connect callback parseable even on WPS engines without
// module support. Only the trusted spreadsheet registration loads a module.
var liveDocumentStartupQueued=false;
function LiveDocumentStartup() {
  if(liveDocumentStartupQueued||!/^\/wps-addon\/local\/[a-f0-9]{64}\//.test(window.location.pathname))return;
  liveDocumentStartupQueued=true;
  var script=document.createElement('script');
  script.type='module';
  script.src='/bridge/wps-startup.js';
  document.head.appendChild(script);
}
if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',LiveDocumentStartup,{once:true});
else LiveDocumentStartup();
