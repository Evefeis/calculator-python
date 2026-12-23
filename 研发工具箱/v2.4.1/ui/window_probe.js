// Runs only when Rust explicitly enables the hidden, isolated integration probe.
async function runWindowProbe() {
  const report={version:'UI08',scope:'Hidden native Tauri/WebView2 resize; no desktop capture or visual drag verification',checks:[],failures:[]};
  const call=(action,data={})=>invoke('cmd_window_probe',{action,data});
  try {
    for(const route of ['home','projects','cost','lead','second','rd','settings']) {
      showPage(route);
      for(const height of [820,740,650,700,900,780]) {
        const width=height===700?1024:1280;
        await call('resize',{width,height});
        let sample;
        // Hidden WebViews don't run rAF regularly; allow the real browser process
        // to consume native SetBounds, then force layout by reading its geometry.
        for(let attempt=0;attempt<20;attempt++) {
          await new Promise(resolve=>setTimeout(resolve,50));
          const native=await call('inspect');
          const footer=document.querySelector('.statusbar').getBoundingClientRect();
          const foot=document.querySelector('.side-foot').getBoundingClientRect();
          const sidebar=document.querySelector('.sidebar').getBoundingClientRect();
          const background=getComputedStyle(document.body).backgroundColor;
          sample={route,width,height,native,viewport:{width:innerWidth,height:innerHeight,dpr:devicePixelRatio},
            footerBottom:footer.bottom,sideBottom:foot.bottom,sidebarBottom:sidebar.bottom,background};
          if(Math.abs(innerWidth*devicePixelRatio-native.width)<=1 &&
             Math.abs(innerHeight*devicePixelRatio-native.height)<=1)break;
        }
        report.checks.push(sample);
        if(!sample.native.noRedirectionBitmap ||
           Math.abs(sample.viewport.width*sample.viewport.dpr-sample.native.width)>1 ||
           Math.abs(sample.viewport.height*sample.viewport.dpr-sample.native.height)>1 ||
           Math.abs(sample.footerBottom-sample.viewport.height)>1 ||
           Math.abs(sample.sideBottom-sample.sidebarBottom)>1 ||
           sample.background==='rgba(0, 0, 0, 0)') report.failures.push(sample);
      }
    }
  } catch(error) {report.failures.push({error:String(error)});}
  await call('finish',report);
}
