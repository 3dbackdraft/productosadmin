const form = document.querySelector("#product-form");
const photosInput = document.querySelector("#photos");
const preview = document.querySelector("#photo-preview");
const statusBox = document.querySelector("#status");
const submitButton = form.querySelector('button[type="submit"]');
const suggested = document.querySelector("#suggested-price");
let selectedPhotos = [];

const money = value => new Intl.NumberFormat("es-AR",{style:"currency",currency:"ARS",maximumFractionDigits:0}).format(Number(value)||0);

function updateSuggested(){
  const data = new FormData(form);
  suggested.value = money((Number(data.get("precioCosto"))||0)*(Number(data.get("beneficio"))||0));
}

function renderPhotos(){
  preview.innerHTML = "";
  selectedPhotos.forEach((file,index)=>{
    const item = document.createElement("div");
    item.className = "preview";
    const img = document.createElement("img");
    img.src = URL.createObjectURL(file);
    img.alt = file.name;
    const tag = document.createElement("span");
    tag.textContent = index === 0 ? "Principal" : `Foto ${index+1}`;
    const remove = document.createElement("button");
    remove.type = "button";
    remove.textContent = "×";
    remove.setAttribute("aria-label",`Quitar ${file.name}`);
    remove.onclick = ()=>{selectedPhotos.splice(index,1);renderPhotos()};
    item.append(img,tag,remove);
    preview.append(item);
  });
}

function addPhotos(files){
  [...files].filter(file=>file.type.startsWith("image/")).forEach(file=>{
    if(!selectedPhotos.some(current=>current.name===file.name&&current.size===file.size)) selectedPhotos.push(file);
  });
  renderPhotos();
}

function fileToPayload(file,index){
  return new Promise((resolve,reject)=>{
    const reader = new FileReader();
    reader.onload = ()=>resolve({
      name:file.name,
      mimeType:file.type,
      data:String(reader.result).split(",")[1],
      principal:index===0
    });
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

photosInput.addEventListener("change",e=>addPhotos(e.target.files));
["dragenter","dragover"].forEach(type=>document.querySelector("#dropzone").addEventListener(type,e=>{e.preventDefault();e.currentTarget.classList.add("drag")}));
["dragleave","drop"].forEach(type=>document.querySelector("#dropzone").addEventListener(type,e=>{e.preventDefault();e.currentTarget.classList.remove("drag");if(type==="drop")addPhotos(e.dataTransfer.files)}));
form.addEventListener("input",updateSuggested);

form.addEventListener("submit",async event=>{
  event.preventDefault();
  const apiUrl = window.BACKDRAFT_CONFIG?.apiUrl?.trim();
  if(!apiUrl){
    statusBox.className = "status error";
    statusBox.textContent = "Falta conectar la URL de Apps Script en config.js.";
    return;
  }
  submitButton.disabled = true;
  statusBox.className = "status";
  statusBox.textContent = "Guardando producto y preparando sus fotos…";
  try{
    const values = Object.fromEntries(new FormData(form).entries());
    values.destacado = form.elements.destacado.checked;
    values.precioSugerido = (Number(values.precioCosto)||0)*(Number(values.beneficio)||0);
    const images = await Promise.all(selectedPhotos.map(fileToPayload));
    const response = await fetch(apiUrl,{
      method:"POST",
      headers:{"Content-Type":"text/plain;charset=utf-8"},
      body:JSON.stringify({action:"addProduct",product:values,images})
    });
    const result = await response.json();
    if(!result.ok) throw new Error(result.error||"No se pudo guardar.");
    statusBox.className = "status success";
    statusBox.textContent = `${result.code} fue guardado correctamente.`;
    form.reset();
    form.elements.cantidadPack.value = 1;
    form.elements.material.value = "PLA";
    form.elements.beneficio.value = 1.2;
    selectedPhotos = [];
    renderPhotos();
    updateSuggested();
    document.querySelector("#next-code").textContent = result.nextCode||"3DB-…";
  }catch(error){
    statusBox.className = "status error";
    statusBox.textContent = error.message;
  }finally{submitButton.disabled=false}
});

async function loadNextCode(){
  const apiUrl = window.BACKDRAFT_CONFIG?.apiUrl?.trim();
  if(!apiUrl) return;
  try{
    const response = await fetch(`${apiUrl}?action=nextCode`);
    const result = await response.json();
    if(result.ok) document.querySelector("#next-code").textContent = result.code;
  }catch(_){}
}
updateSuggested();
loadNextCode();
