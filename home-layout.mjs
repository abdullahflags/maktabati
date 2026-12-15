// Reserve a photo area only when the complete home content fits below it.
export function homePhotoGap(available,content,preferred,bottom=16){
 return Math.max(0,Math.min(preferred,available-content-bottom));
}
export function installHomeLayout(doc=document,win=window){
 const main=doc.querySelector('main'),copy=doc.querySelector('.hero-copy'),hero=doc.querySelector('.hero');
 if(!main||!copy||!hero)return;
 let frame;
 const update=()=>{
  frame=undefined;
  const available=main.clientHeight,content=copy.getBoundingClientRect().height;
  const preferred=win.matchMedia('(max-width:760px)').matches?230:190;
  const gap=homePhotoGap(available,content,preferred);
  hero.style.setProperty('--library-photo-space',gap+'px');
 };
 const schedule=()=>{if(frame===undefined)frame=win.requestAnimationFrame(update);};
 const observer=new ResizeObserver(schedule);observer.observe(main);observer.observe(copy);
 win.addEventListener('resize',schedule);win.visualViewport?.addEventListener('resize',schedule);
 doc.fonts?.ready.then(schedule);schedule();
 return ()=>{observer.disconnect();win.removeEventListener('resize',schedule);win.visualViewport?.removeEventListener('resize',schedule);if(frame!==undefined)win.cancelAnimationFrame(frame);};
}
