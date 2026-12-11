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
