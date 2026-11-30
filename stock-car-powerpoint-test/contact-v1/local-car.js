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
function validate(bytes){
 const v=new DataView(bytes);
 if(bytes.byteLength<28||bytes.byteLength>80*1024*1024||v.getUint32(0,true)!==0x46546c67||v.getUint32(4,true)!==2||v.getUint32(8,true)!==bytes.byteLength)throw Error('Choose the prepared Late Model .glb file.');
 const n=v.getUint32(12,true);
 if(n<2||n>2*1024*1024||20+n>bytes.byteLength||v.getUint32(16,true)!==0x4e4f534a)throw Error('The model file is not valid.');
 const cfg=JSON.parse(new TextDecoder().decode(new Uint8Array(bytes,20,n)));
 function hasExternal(o){return o&&typeof o==='object'&&Object.entries(o).some(([k,w])=>(k==='uri'&&typeof w==='string'&&!w.startsWith('data:'))||hasExternal(w));}
 if(hasExternal(cfg))throw Error('This file has external textures. Use the prepared, self-contained Late Model.');
 if(!['LF','RF','LR','RR'].every(pos=>cfg.nodes?.some(n=>n.name==='WHEEL_'+pos)))throw Error('This is not the original Late Model file.');
}
async function start(bytes){
 validate(bytes);
 const manager=new T.LoadingManager();
 manager.setURLModifier(u=>{if(/^blob:|^data:/i.test(u))return u;throw Error('External model resources are disabled.');});
 const gltf=await new GLTFLoader(manager).parseAsync(bytes,'');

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
 const model=gltf.scene;scene.add(model);model.updateMatrixWorld(true);
 model.traverse(o=>{if(!o.isMesh)return;for(const m of Array.isArray(o.material)?o.material:[o.material]){
  if(m.name==='GLASS'||m.name==='WINDSCREEN'){m.transparent=true;m.opacity=.44;m.depthWrite=false;}
  if(o.userData.kn5Visible===0||o.userData.kn5Renderable===0||o.userData.kn5Active===0)o.visible=false;
 }});
 model.updateMatrixWorld(true);
 const bounds=new T.Box3();
 model.traverseVisible(o=>{if(o.isMesh){o.geometry.computeBoundingBox();bounds.union(o.geometry.boundingBox.clone().applyMatrix4(o.matrixWorld));}});
 const size=bounds.getSize(V(0,0,0)),center=bounds.getCenter(V(0,0,0)),scale=6.6/Math.max(size.x,size.y,size.z);
 model.scale.setScalar(scale);model.position.set(-center.x*scale,-bounds.min.y*scale,-center.z*scale);model.updateMatrixWorld(true);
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
 for(const pos of ['LF','RF','LR','RR']){
   const wheel=model.getObjectByName('WHEEL_'+pos);
   if(!wheel)throw Error('Missing wheel anchor: '+pos);
   const p=wheel.getWorldPosition(V(0,0,0));
   const pad=new T.Mesh(pill(.32,.26,.05),marker.clone());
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
 canvas.addEventListener('webglcontextlost',e=>{e.preventDefault();loading.hidden=false;$('file-status').textContent='The 3D view stopped. Reopen this slide to retry.';});
 new ResizeObserver(resize).observe(stage); resize();select(mode);
 stage.dataset.ready='true';stage.dataset.patches='4';loading.hidden=true;
}
const picker=$('model-file'), remember=$('remember-model'), forget=$('forget-model'), status=$('file-status');
const DB='sbrs-contact-patch-local-cache-v1', KEY='coach-selected-stock-car';
function storage(mode,method,value){
 return new Promise((resolve,reject)=>{
  const request=indexedDB.open(DB,1);
  request.onupgradeneeded=()=>request.result.createObjectStore('vehicles');
  request.onerror=()=>reject(request.error);
  request.onblocked=()=>reject(new Error('Browser storage is unavailable.'));
  request.onsuccess=()=>{
   const db=request.result;
   try{
    const t=db.transaction('vehicles',mode), store=t.objectStore('vehicles');
    const q=method==='put'?store.put(value,KEY):store[method](KEY);
    t.oncomplete=()=>{db.close();resolve(q.result);};
    t.onabort=t.onerror=()=>{db.close();reject(t.error||q.error);};
   }catch(e){db.close();reject(e);}
  };
 });
}
async function launch(file){
 if(file.size>80*1024*1024)throw Error('Model is too large.');
 await start(await file.arrayBuffer());
}
function transient(message){badge.textContent=message;}
picker.addEventListener('change',async()=>{
 const file=picker.files?.[0];if(!file)return;
 picker.disabled=true;status.textContent='Opening the original model…';const save=remember.checked;
 try{
  await launch(file);
  if(save){
   try{await storage('readwrite','put',file);forget.hidden=false;transient('Model remembered on this browser');}
   catch{transient('Model loaded but browser storage is unavailable');}
  }
 }catch(e){status.textContent=e?.message||'Could not open this file.';picker.disabled=false;picker.value='';}
});
forget.onclick=async()=>{
 try{await storage('readwrite','delete'); forget.hidden=true;transient('Saved model removed');}
 catch{transient('Could not remove the saved model');}
};
(async()=>{
 picker.disabled=true;
 try{
  let timer;
  const file=await Promise.race([storage('readonly','get'),new Promise(r=>{timer=setTimeout(r,2000);})]).finally(()=>clearTimeout(timer));
  if(file){status.textContent='Opening the car remembered on this browser…';await launch(file);forget.hidden=false;transient('Remembered model loaded');}
 }catch{status.textContent='Choose the model file from this computer.';}
 finally{picker.disabled=false;}
})();
