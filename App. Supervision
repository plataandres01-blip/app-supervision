<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<title>App Supervisión</title>

<link rel="manifest" href="manifest.json">
<meta name="theme-color" content="#007bff">

<script src="https://unpkg.com/docx@7.7.0/build/index.js"></script>

<style>
body { font-family: Arial; background:#f4f6f9; padding:10px; }
.container { background:white; padding:15px; border-radius:10px; }

input, textarea, select {
  width:100%; padding:8px; margin:5px 0 15px;
}

button {
  width:100%; padding:10px; margin-top:5px;
  background:#007bff; color:white; border:none;
}

.card { background:#e9ecef; padding:10px; margin:10px 0; }
.hidden { display:none; }

#visor {
  white-space: pre-wrap;
  background:#000;
  color:#0f0;
  padding:10px;
  margin-top:10px;
}

img {
  width:100%;
  margin-top:10px;
  border-radius:8px;
}
</style>
</head>

<body>

<div class="container">

<div id="login">
<h3>Ingreso</h3>

<select id="usuario">
<option value="Plata">Supervisor Plata</option>
<option value="Garcia">Supervisor García</option>
</select>

<input type="password" id="clave">
<button onclick="ingresar()">Ingresar</button>
</div>

<div id="app" class="hidden">

<input id="supervisor" readonly>
<input type="date" id="inicio">
<input type="date" id="fin">

<textarea id="personal" placeholder="Personal"></textarea>
<textarea id="novedades" placeholder="Novedades"></textarea>
<textarea id="estado" placeholder="Estado"></textarea>
<textarea id="llamados" placeholder="Llamados"></textarea>
<textarea id="recomendaciones" placeholder="Recomendaciones"></textarea>

<input type="file" id="foto" accept="image/*">
<img id="preview">

<button onclick="guardar()">💾 Guardar</button>
<button onclick="verHistorial()">📂 Historial</button>

<div id="historial"></div>

<h3>📄 Vista del informe</h3>
<div id="visor"></div>
<img id="visorFoto">

<button onclick="copiarInforme()">📋 Copiar</button>
<button onclick="descargarWord()">📄 Word</button>

</div>
</div>

<script type="module">

import { initializeApp } from "https://www.gstatic.com/firebasejs/10.7.1/firebase-app.js";
import { getFirestore, addDoc, collection, getDocs, doc, getDoc, deleteDoc, updateDoc } from "https://www.gstatic.com/firebasejs/10.7.1/firebase-firestore.js";

const firebaseConfig = {
  apiKey: "AIzaSyDk4c-dErptFK8vPYCsLPfil6fA7WE4DDU",
  authDomain: "seguridad-los-plata.firebaseapp.com",
  projectId: "seguridad-los-plata",
};

const appFirebase = initializeApp(firebaseConfig);
const db = getFirestore(appFirebase);

let textoActual = "";
let usuarioActivo = "";
let editId = null;
let fotoActual = "";

// LOGIN
window.ingresar = function(){
  if((usuario.value==="Plata" && clave.value==="1234") ||
     (usuario.value==="Garcia" && clave.value==="5678")){
    usuarioActivo = usuario.value;
    login.classList.add("hidden");
    app.classList.remove("hidden");
    supervisor.value = usuario.value;
  } else {
    alert("Clave incorrecta");
  }
}

// FOTO
foto.addEventListener("change", e=>{
  let reader = new FileReader();
  reader.onload = x=>{
    preview.src = x.target.result;
    fotoActual = x.target.result;
  };
  if(e.target.files[0]) reader.readAsDataURL(e.target.files[0]);
});

// GUARDAR
window.guardar = async ()=>{
  let data = {
    supervisor: supervisor.value,
    inicio: inicio.value,
    fin: fin.value,
    personal: personal.value,
    novedades: novedades.value,
    estado: estado.value,
    llamados: llamados.value,
    recomendaciones: recomendaciones.value,
    foto: fotoActual
  };

  if(editId){
    await updateDoc(doc(db,"informes",editId), data);
    editId = null;
    alert("Actualizado");
  } else {
    await addDoc(collection(db,"informes"), data);
    alert("Guardado");
  }
}

// HISTORIAL
window.verHistorial = async ()=>{
  historial.innerHTML="";
  const data = await getDocs(collection(db,"informes"));

  data.forEach(docSnap=>{
    let inf = docSnap.data();
    let id = docSnap.id;

    historial.innerHTML += `
    <div class="card">
      ${inf.supervisor} - ${inf.inicio}
      <button onclick="ver('${id}')">Ver</button>
      ${usuarioActivo==="Plata" ? `
      <button onclick="editar('${id}')">Editar</button>
      <button onclick="borrar('${id}')">Eliminar</button>` : ""}
    </div>`;
  });
}

// VER
window.ver = async (id)=>{
  let d = await getDoc(doc(db,"informes",id));
  let inf = d.data();

  textoActual = `
INFORME DE NOVEDADES
Bosques de los Comuneros Etapa 1

Supervisor: ${inf.supervisor}
Periodo: ${inf.inicio} - ${inf.fin}

PERSONAL:
${inf.personal}

NOVEDADES:
${inf.novedades}

ESTADO:
${inf.estado}

LLAMADOS:
${inf.llamados}

RECOMENDACIONES:
${inf.recomendaciones}
`;

  visor.innerText = textoActual;
  visorFoto.src = inf.foto || "";
}

// EDITAR
window.editar = async (id)=>{
  editId = id;
  let d = await getDoc(doc(db,"informes",id));
  let inf = d.data();

  supervisor.value = inf.supervisor;
  inicio.value = inf.inicio;
  fin.value = inf.fin;
  personal.value = inf.personal;
  novedades.value = inf.novedades;
  estado.value = inf.estado;
  llamados.value = inf.llamados;
  recomendaciones.value = inf.recomendaciones;
  preview.src = inf.foto;
  fotoActual = inf.foto;
}

// BORRAR
window.borrar = async (id)=>{
  if(confirm("Eliminar?")){
    await deleteDoc(doc(db,"informes",id));
    verHistorial();
  }
}

// WORD
window.descargarWord = async ()=>{
  const { Document, Packer, Paragraph, TextRun, ImageRun } = window.docx;

  let elementos = [];

  textoActual.split("\n").forEach(linea=>{
    elementos.push(new Paragraph({
      children: [new TextRun(linea)]
    }));
  });

  if(visorFoto.src){
    let res = await fetch(visorFoto.src);
    let blob = await res.blob();
    let arrayBuffer = await blob.arrayBuffer();

    elementos.push(new Paragraph({
      children: [
        new ImageRun({
          data: arrayBuffer,
          transformation: { width: 400, height: 300 }
        })
      ]
    }));
  }

  const doc = new Document({
    sections: [{ children: elementos }]
  });

  const blob = await Packer.toBlob(doc);

  let link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  link.download = "informe.docx";
  link.click();
}

</script>

</body>
</html>
