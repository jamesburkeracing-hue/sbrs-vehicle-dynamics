import * as T from 'three';
import {GLTFLoader} from 'three/addons/loaders/GLTFLoader.js';
const $=id=>document.getElementById(id);
const viewButtons=[...document.querySelectorAll('[data-view]')],toggle=$('show-patches'),stage=$('stage'),badge=$('office'),loading=$('initial');
viewButtons.forEach(b=>b.disabled=true); toggle.disabled=true;
const noOffice=setTimeout(()=>{badge.textContent='Office connection not confirmed';},7500);
if(window.Office?.onReady)Office.onReady(info=>{
  clearTimeout(noOffice);
  badge.textContent=info?.host && info.host===Office.HostType?.PowerPoint?'PowerPoint connected':info?.host?'Office host: '+info.host:'Browser preview';
}).catch(()=>{clearTimeout(noOffice);badge.textContent='Browser preview';});
else clearTimeout(noOffice),badge.textContent='Browser preview';
const V=(x,y,z)=>new T.Vector3(x,y,z);
async function start(){
 const renderer=new T.WebGLRenderer({antialias:true, alpha:false});
 renderer.setPixelRatio(Math.min(devicePixelRatio||1,1.7));
 renderer.setClearColor(0x191a20);
 renderer.outputColorSpace=T.SRGBColorSpace;
 renderer.toneMapping=T.ACESFilmicToneMapping; renderer.toneMappingExposure=1.34;
 stage.appendChild(renderer.domElement);
 const scene=new T.Scene(), cam=new T.PerspectiveCamera(37,1,.05,100);
 scene.add(new T.HemisphereLight(0xe0e8ff,0x9a9baa,3.1));
 for(const [p,s] of [[V(3,6,4),3.0],[V(-5,-4,-3),2.7],[V(-1,4,-5),2]]){
  const light=new T.DirectionalLight(0xffffff,s);light.position.copy(p);scene.add(light);
 }
 const grid=new T.GridHelper(20,40,0x656572,0x393a43);
 grid.position.y=-.04; grid.material.transparent=true; grid.material.opacity=.66;scene.add(grid);
 const gltf=await new GLTFLoader().loadAsync('./late-model.glb');
 const model=gltf.scene;scene.add(model);model.updateMatrixWorld(true);
 model.traverse(o=>{if(!o.isMesh)return;for(const m of Array.isArray(o.material)?o.material:[o.material]){
  if(m.name==='paint')m.color.set(0xb60f23);
  if(m.name==='accent')m.color.set(0xd2d4d9);
 }});
 const patches=new T.Group();
 scene.add(patches);
 const marker=new T.MeshBasicMaterial({color:0xfe223d,transparent:true,opacity:.92,depthTest:false});
 const centerRing=new T.MeshBasicMaterial({color:0xffabb5,depthTest:false,side:T.DoubleSide});
 function pill(w,h,r){
  const s=new T.Shape(), x=-w/2,y=-h/2;
  s.moveTo(x+r,y);s.lineTo(x+w-r,y);s.quadraticCurveTo(x+w,y,x+w,y+r);
  s.lineTo(x+w,y+h-r);s.quadraticCurveTo(x+w,y+h,x+w-r,y+h);
  s.lineTo(x+r,y+h);s.quadraticCurveTo(x,y+h,x,y+h-r);s.lineTo(x,y+r);s.quadraticCurveTo(x,y,x+r,y);
  return new T.ShapeGeometry(s);
 }
 for(const pos of ['front-right','front-left','rear-right','rear-left']){
   const wheel=model.getObjectByName('wheel-'+pos);
   if(!wheel)throw Error('Missing wheel anchor: '+pos);
   const p=wheel.getWorldPosition(V(0,0,0));
   const pad=new T.Mesh(pill(.34,.27,.06),marker.clone());
   pad.material.side=T.DoubleSide;pad.position.set(p.x,.014,p.z);pad.rotation.x=-Math.PI/2;pad.renderOrder=12;pad.name=pos;patches.add(pad);
   const ring=new T.Mesh(new T.RingGeometry(.027,.043,24),centerRing);ring.position.set(p.x,.022,p.z);ring.rotation.x=-Math.PI/2;ring.renderOrder=13;patches.add(ring);
 }
 const target=V(0,.35,0), home={angle:V(6,4.1,7.7),top:V(0,10.4,.001),under:V(0,-10.1,.001)};
 let mode='angle', theta=.66,elev=.37,radius=10, zoom=1, aspect=1;
 function paint(){
   const dist=1/zoom*Math.max(1,1.22/aspect);
   if(mode==='angle'){const c=Math.cos(elev);cam.position.set(Math.sin(theta)*c*radius*dist,Math.sin(elev)*radius*dist+.35,Math.cos(theta)*c*radius*dist);cam.up.set(0,1,0);}
   else{cam.position.copy(home[mode]).multiplyScalar(dist*(aspect>1.35?.81:1));if(aspect>1.35)cam.up.set(1,0,0);else cam.up.set(0,0,1); }
   cam.lookAt(target);grid.visible=mode!=='under';patches.visible=toggle.checked;
   for(const o of patches.children)o.material.depthTest=mode==='angle';
   renderer.render(scene,cam);
 }
 function resize(){const w=stage.clientWidth,h=stage.clientHeight;if(!w||!h)return;aspect=w/h;cam.aspect=aspect;cam.updateProjectionMatrix();renderer.setSize(w,h,false);paint();}
 function select(value){
   mode=value; zoom=1;theta=.66;elev=.37;
   viewButtons.forEach(b=>b.setAttribute('aria-pressed',String(b.dataset.view===mode)));
   $('caption').innerHTML=mode==='under'?'<b>Under glass:</b> Four patches, one beneath each tire. The red shapes are illustrative.':'<b>Red = tire contact area.</b> Illustrative locations, not a pressure reading.';
   stage.dataset.view=mode;paint();
 }
 viewButtons.forEach(btn=>{btn.disabled=false;btn.addEventListener('click',()=>select(btn.dataset.view));});
 toggle.disabled=false;toggle.addEventListener('change',paint);
 const canvas=renderer.domElement;
 let drag=null;
 canvas.addEventListener('pointerdown',e=>{if(mode!=='angle')return;drag={id:e.pointerId,x:e.clientX,y:e.clientY};canvas.setPointerCapture(e.pointerId);});
 canvas.addEventListener('pointermove',e=>{if(drag?.id!==e.pointerId)return;theta-=(e.clientX-drag.x)*.008;elev=T.MathUtils.clamp(elev+(e.clientY-drag.y)*.006,.06,1.52);drag.x=e.clientX;drag.y=e.clientY;paint();});
 canvas.addEventListener('lostpointercapture',()=>drag=null);
 canvas.addEventListener('wheel',e=>{e.preventDefault();zoom=T.MathUtils.clamp(zoom*Math.exp(-e.deltaY*.0012),.64,1.72);paint();},{passive:false});
 canvas.addEventListener('webglcontextlost',e=>{e.preventDefault();loading.hidden=false;loading.textContent='The 3D view stopped. Reopen this slide to retry.';});
 new ResizeObserver(resize).observe(stage); resize();select(mode);
 stage.dataset.ready='true';stage.dataset.patches='4';loading.hidden=true;
}
start().catch(err=>{console.error(err); loading.textContent='The model did not load. Reopen the slide to retry.'});
