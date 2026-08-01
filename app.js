const form = document.querySelector("#product-form");
const photosInput = document.querySelector("#photos");
const preview = document.querySelector("#photo-preview");
const statusBox = document.querySelector("#status");
const submitButton = form.querySelector('button[type="submit"]');
const suggested = document.querySelector("#suggested-price");
const existingPicker = document.querySelector("#existing-picker");
const existingSelect = document.querySelector("#existing-product");
const existingPhotos = document.querySelector("#existing-photos");
const existingPhotoList = document.querySelector("#existing-photo-list");
let selectedPhotos = [];
let products = [];
let mode = "add";
let editingCode = "";

const money = value => new Intl.NumberFormat("es-AR", {
  style: "currency",
  currency: "ARS",
  maximumFractionDigits: 0
}).format(Number(value) || 0);

function parseLocaleNumber(value) {
  if (typeof value === "number") return value;
  let clean = String(value || "").replace(/[^\d,.-]/g, "");
  const comma = clean.lastIndexOf(",");
  const dot = clean.lastIndexOf(".");
  if (comma !== -1 && dot !== -1) {
    clean = comma > dot
      ? clean.replace(/\./g, "").replace(",", ".")
      : clean.replace(/,/g, "");
  } else if (comma !== -1) {
    clean = clean.length - comma - 1 === 3
      ? clean.replace(/,/g, "")
      : clean.replace(",", ".");
  } else if (dot !== -1 && clean.length - dot - 1 === 3) {
    clean = clean.replace(/\./g, "");
  }
  return Number(clean) || 0;
}

function updateSuggested() {
  const data = new FormData(form);
  suggested.value = money(
    parseLocaleNumber(data.get("precioCosto")) *
    parseLocaleNumber(data.get("beneficio"))
  );
}

function renderPhotos() {
  preview.innerHTML = "";
  selectedPhotos.forEach((file, index) => {
    const item = document.createElement("div");
    item.className = "preview";
    const img = document.createElement("img");
    img.src = URL.createObjectURL(file);
    img.alt = file.name;
    const tag = document.createElement("span");
    tag.textContent = mode === "add" && index === 0
      ? "Principal"
      : `Nueva ${index + 1}`;
    const remove = document.createElement("button");
    remove.type = "button";
    remove.textContent = "×";
    remove.setAttribute("aria-label", `Quitar ${file.name}`);
    remove.onclick = () => {
      selectedPhotos.splice(index, 1);
      renderPhotos();
    };
    item.append(img, tag, remove);
    preview.append(item);
  });
}

function renderExistingPhotos(images) {
  existingPhotoList.innerHTML = "";
  existingPhotos.hidden = !images.length;
  images.forEach((url, index) => {
    const item = document.createElement("div");
    item.className = "preview";
    item.innerHTML = `
      <img src="${url}" alt="Foto actual ${index + 1}">
      <span>${index === 0 ? "Principal" : `Foto ${index + 1}`}</span>
    `;
    existingPhotoList.append(item);
  });
}

function addPhotos(files) {
  [...files]
    .filter(file => file.type.startsWith("image/"))
    .forEach(file => {
      const duplicated = selectedPhotos.some(current =>
        current.name === file.name && current.size === file.size
      );
      if (!duplicated) selectedPhotos.push(file);
    });
  renderPhotos();
}

function fileToPayload(file, index) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve({
      name: file.name,
      mimeType: file.type,
      data: String(reader.result).split(",")[1],
      principal: mode === "add" && index === 0
    });
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

function resetForm() {
  form.reset();
  form.elements.cantidadPack.value = 1;
  form.elements.material.value = "PLA";
  form.elements.precioCosto.value = 0;
  form.elements.beneficio.value = 1.2;
  selectedPhotos = [];
  editingCode = "";
  renderPhotos();
  renderExistingPhotos([]);
  updateSuggested();
}

function setMode(nextMode) {
  mode = nextMode;
  resetForm();
  document.querySelector("#mode-add").classList.toggle(
    "active",
    mode === "add"
  );
  document.querySelector("#mode-edit").classList.toggle(
    "active",
    mode === "edit"
  );
  existingPicker.hidden = mode !== "edit";
  submitButton.textContent = mode === "edit"
    ? "Guardar cambios"
    : "Guardar producto";
  document.querySelector("#photo-help").textContent = mode === "edit"
    ? "Las fotos seleccionadas se agregarán a las que el producto ya tiene."
    : "La primera será la foto principal.";
  statusBox.textContent = mode === "edit"
    ? "Seleccioná un producto para comenzar."
    : "";
  if (mode === "add") loadNextCode();
}

function populateProduct(product) {
  editingCode = product.codigo;
  form.elements.categoria.value = product.categoria || "";
  form.elements.subcategoria.value = product.subcategoria || "";
  form.elements.producto.value = product.producto || "";
  form.elements.cantidadPack.value = product.cantidadPack || 1;
  form.elements.material.value = product.material || "PLA";
  form.elements.tamano.value = product.tamano || "";
  form.elements.stl.value = product.stl || "";
  form.elements.descripcion.value = product.descripcion || "";
  form.elements.precioCosto.value = product.precioCosto || 0;
  form.elements.beneficio.value = product.beneficio || 1.2;
  form.elements.precioVenta.value = product.precioVenta || 0;
  document.querySelector("#next-code").textContent = product.codigo;
  renderExistingPhotos(product.imagenes || []);
  updateSuggested();
  statusBox.textContent = `Editando ${product.codigo}.`;
}

function populateProductOptions() {
  existingSelect.innerHTML =
    '<option value="">Seleccionar producto…</option>' +
    products.map(product =>
      `<option value="${product.codigo}">${product.codigo} · ${product.producto}</option>`
    ).join("");

  const categories = [...new Set(
    products.map(product => product.categoria).filter(Boolean)
  )];
  document.querySelector("#categorias").innerHTML = categories
    .map(value => `<option>${value}</option>`)
    .join("");

  const subcategories = [...new Set(
    products.map(product => product.subcategoria).filter(Boolean)
  )];
  document.querySelector("#subcategorias").innerHTML = subcategories
    .map(value => `<option>${value}</option>`)
    .join("");
}

photosInput.addEventListener("change", event =>
  addPhotos(event.target.files)
);

["dragenter", "dragover"].forEach(type =>
  document.querySelector("#dropzone").addEventListener(type, event => {
    event.preventDefault();
    event.currentTarget.classList.add("drag");
  })
);

["dragleave", "drop"].forEach(type =>
  document.querySelector("#dropzone").addEventListener(type, event => {
    event.preventDefault();
    event.currentTarget.classList.remove("drag");
    if (type === "drop") addPhotos(event.dataTransfer.files);
  })
);

document.querySelector("#mode-add").onclick = () => setMode("add");
document.querySelector("#mode-edit").onclick = () => setMode("edit");

existingSelect.addEventListener("change", () => {
  const selectedCode = existingSelect.value;
  resetForm();
  const product = products.find(item =>
    item.codigo === selectedCode
  );
  existingSelect.value = selectedCode;
  if (product) {
    populateProduct(product);
    loadExistingImages(product.codigo);
  }
});

form.addEventListener("input", updateSuggested);

form.addEventListener("submit", async event => {
  event.preventDefault();
  const apiUrl = window.BACKDRAFT_CONFIG?.apiUrl?.trim();
  if (!apiUrl) {
    statusBox.className = "status error";
    statusBox.textContent =
      "Falta conectar la URL de Apps Script en config.js.";
    return;
  }
  if (mode === "edit" && !editingCode) {
    statusBox.className = "status error";
    statusBox.textContent = "Primero seleccioná un producto.";
    return;
  }

  submitButton.disabled = true;
  statusBox.className = "status";
  statusBox.textContent = mode === "edit"
    ? "Guardando cambios y fotografías…"
    : "Guardando producto y preparando sus fotos…";

  try {
    const values = Object.fromEntries(new FormData(form).entries());
    values.codigo = editingCode;
    values.precioSugerido =
      parseLocaleNumber(values.precioCosto) *
      parseLocaleNumber(values.beneficio);
    const images = await Promise.all(
      selectedPhotos.map(fileToPayload)
    );
    const response = await fetch(apiUrl, {
      method: "POST",
      headers: {"Content-Type": "text/plain;charset=utf-8"},
      body: JSON.stringify({
        action: mode === "edit" ? "updateProduct" : "addProduct",
        product: values,
        images
      })
    });
    const result = await response.json();
    if (!result.ok) {
      throw new Error(result.error || "No se pudo guardar.");
    }

    statusBox.className = "status success";
    statusBox.textContent = mode === "edit"
      ? `${result.code} fue actualizado correctamente.`
      : `${result.code} fue guardado correctamente.`;
    await loadProducts();
    if (mode === "edit") {
      existingSelect.value = result.code;
      const updated = products.find(item =>
        item.codigo === result.code
      );
      resetForm();
      existingSelect.value = result.code;
      if (updated) {
        populateProduct(updated);
        loadExistingImages(updated.codigo);
      }
    } else {
      resetForm();
      document.querySelector("#next-code").textContent =
        result.nextCode || "3DB-…";
    }
  } catch (error) {
    statusBox.className = "status error";
    statusBox.textContent = error.message;
  } finally {
    submitButton.disabled = false;
  }
});

async function loadProducts() {
  const apiUrl = window.BACKDRAFT_CONFIG?.apiUrl?.trim();
  if (!apiUrl) return;
  const response = await fetch(`${apiUrl}?action=list`);
  const result = await response.json();
  if (!result.ok) throw new Error(result.error);
  products = result.products || [];
  populateProductOptions();
}

async function loadExistingImages(code) {
  const apiUrl = window.BACKDRAFT_CONFIG?.apiUrl?.trim();
  if (!apiUrl || !code) return;
  try {
    const response = await fetch(
      `${apiUrl}?action=images&code=${encodeURIComponent(code)}`
    );
    const result = await response.json();
    if (result.ok && editingCode === code) {
      renderExistingPhotos(result.images || []);
    }
  } catch (_) {}
}

async function loadNextCode() {
  const apiUrl = window.BACKDRAFT_CONFIG?.apiUrl?.trim();
  if (!apiUrl) return;
  try {
    const response = await fetch(`${apiUrl}?action=nextCode`);
    const result = await response.json();
    if (result.ok) {
      document.querySelector("#next-code").textContent = result.code;
    }
  } catch (_) {}
}

updateSuggested();
loadProducts().catch(error => {
  statusBox.className = "status error";
  statusBox.textContent = error.message;
});
loadNextCode();
