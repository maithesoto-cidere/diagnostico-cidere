import { useState, useEffect, useRef, useMemo, Component } from "react";

/* ═══════════════════════════════════════════
   SUPABASE CLIENT (REST directo, sin SDK)
═══════════════════════════════════════════ */
const SB_URL = "https://bgkrorydgyuaxzeglfwu.supabase.co";
const SB_KEY = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6ImJna3JvcnlkZ3l1YXh6ZWdsZnd1Iiwicm9sZSI6ImFub24iLCJpYXQiOjE3ODIxNTMyMTksImV4cCI6MjA5NzcyOTIxOX0.tG_fji6n6mK9j95BrekTp33on5WSLkEihLoLmtJ9Bag";
const sbHeaders = {
  "Content-Type": "application/json",
  "apikey": SB_KEY,
  "Authorization": `Bearer ${SB_KEY}`,
  "Prefer": "return=representation",
};

async function sbGet(key) {
  try {
    const r = await fetch(`${SB_URL}/rest/v1/proyectos?id=eq.${encodeURIComponent(key)}&select=data`, { headers: sbHeaders });
    const data = await r.json();
    return data?.[0]?.data ?? null;
  } catch(e) { return null; }
}

async function sbSet(key, value) {
  try {
    await fetch(`${SB_URL}/rest/v1/proyectos`, {
      method: "POST",
      headers: { ...sbHeaders, "Prefer": "resolution=merge-duplicates,return=minimal" },
      body: JSON.stringify({ id: key, data: value, updated_at: new Date().toISOString() })
    });
  } catch(e) { console.error("sbSet error", e); }
}

/* ── Carga de dimensiones/preguntas configurables (tablas "dimensiones" y "preguntas") ──
   Transforma los datos de Supabase a EXACTAMENTE la misma forma que DIMS_BASE, para que
   el resto de la app (formulario, radar, ficha, dashboard, editor, PDFs) no necesite cambios.
   Si algo falla (sin red, tablas vacías, etc.) devuelve null y quien llama debe usar DIMS_BASE
   como respaldo — así la app nunca se queda sin dimensiones para mostrar. */
/* ── Base de Empresas (tabla "empresas"), SEPARADA por programa: la clave es rut + programa_id ── */

const normalizarRut = (rut) => (rut||"").toString().trim().toUpperCase().replace(/\.+/g,"").replace(/\s+/g,"");

async function sbGetEmpresaPorRut(rut, programaId) {
  if (!rut || !programaId) return null;
  try {
    const r = await fetch(`${SB_URL}/rest/v1/empresas?rut=eq.${encodeURIComponent(normalizarRut(rut))}&programa_id=eq.${encodeURIComponent(programaId)}&select=*`, { headers: sbHeaders });
    if (!r.ok) return null;
    const rows = await r.json();
    return rows[0] || null;
  } catch(e) { return null; }
}

async function sbBuscarEmpresasPorNombre(nombre, programaId) {
  const q = (nombre||"").trim();
  if (q.length < 3 || !programaId) return [];
  try {
    const r = await fetch(`${SB_URL}/rest/v1/empresas?nombre=ilike.*${encodeURIComponent(q)}*&programa_id=eq.${encodeURIComponent(programaId)}&select=*&limit=6`, { headers: sbHeaders });
    if (!r.ok) return [];
    return await r.json();
  } catch(e) { return []; }
}

async function sbGetEmpresas(programaId) {
  if (!programaId) return [];
  try {
    const r = await fetch(`${SB_URL}/rest/v1/empresas?programa_id=eq.${encodeURIComponent(programaId)}&select=*&order=nombre`, { headers: sbHeaders });
    if (!r.ok) return [];
    return await r.json();
  } catch(e) { return []; }
}

async function sbGuardarEmpresa(empresa, programaId) {
  try {
    const body = { ...empresa, rut: normalizarRut(empresa.rut), programa_id: programaId, updated_at: new Date().toISOString() };
    const r = await fetch(`${SB_URL}/rest/v1/empresas`, {
      method: "POST",
      headers: { ...sbHeaders, "Prefer": "resolution=merge-duplicates,return=representation" },
      body: JSON.stringify(body)
    });
    if (!r.ok) return { ok:false, error: await r.text() };
    return { ok:true };
  } catch(e) { return { ok:false, error: e?.message || "Error desconocido" }; }
}

async function sbEliminarEmpresa(rut, programaId) {
  try {
    const r = await fetch(`${SB_URL}/rest/v1/empresas?rut=eq.${encodeURIComponent(normalizarRut(rut))}&programa_id=eq.${encodeURIComponent(programaId)}`, { method:"DELETE", headers: sbHeaders });
    return { ok: r.ok };
  } catch(e) { return { ok:false, error: e?.message }; }
}

/* Importa una lista de empresas de una sola vez (upsert por RUT+programa). Filas sin RUT se descartan. */
async function sbImportarEmpresas(lista, programaId) {
  const validas = lista.filter(e => e.rut && normalizarRut(e.rut));
  if (validas.length === 0) return { ok:false, error:"No hay filas con RUT válido para importar." };
  if (!programaId) return { ok:false, error:"Falta el programa al que pertenecen estas empresas." };
  let ok = 0;
  const errores = [];
  for (const e of validas) {
    try {
      const body = { ...e, rut: normalizarRut(e.rut), programa_id: programaId, updated_at: new Date().toISOString() };
      const r = await fetch(`${SB_URL}/rest/v1/empresas`, {
        method: "POST",
        headers: { ...sbHeaders, "Prefer": "resolution=merge-duplicates,return=minimal" },
        body: JSON.stringify(body)
      });
      if (r.ok) ok++;
      else errores.push(`${e.rut}: ${await r.text()}`);
    } catch(err) {
      errores.push(`${e.rut}: ${err?.message||"error desconocido"}`);
    }
  }
  if (ok === 0) return { ok:false, error: errores[0] || "No se pudo importar ninguna fila." };
  return { ok:true, total: ok, errores: errores.length ? errores : undefined };
}

/* Carga SheetJS (xlsx) desde CDN bajo demanda, para leer archivos .xlsx/.csv en el navegador */
let _xlsxLibPromise = null;
function cargarLibExcel() {
  if (_xlsxLibPromise) return _xlsxLibPromise;
  _xlsxLibPromise = new Promise((resolve, reject) => {
    if (window.XLSX) { resolve(); return; }
    const s = document.createElement("script");
    s.src = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
    s.async = true;
    s.onload = () => resolve();
    s.onerror = () => reject(new Error("No se pudo cargar la librería para leer Excel."));
    document.head.appendChild(s);
  });
  return _xlsxLibPromise;
}

async function sbGetDimsPrograma(programaId) {
  try {
    const [rDim, rPreg] = await Promise.all([
      fetch(`${SB_URL}/rest/v1/dimensiones?programa_id=eq.${encodeURIComponent(programaId)}&activo=eq.true&select=*&order=orden`, { headers: sbHeaders }),
      fetch(`${SB_URL}/rest/v1/preguntas?programa_id=eq.${encodeURIComponent(programaId)}&select=*&order=orden`, { headers: sbHeaders }),
    ]);
    if (!rDim.ok || !rPreg.ok) return null; // error de red/servidor: quien llama debe usar su respaldo
    const dimsRaw = await rDim.json();
    const pregsRaw = await rPreg.json();
    if (!Array.isArray(dimsRaw) || dimsRaw.length === 0) return []; // programa válido, simplemente aún sin dimensiones configuradas

    const dims = dimsRaw.map(d => ({
      id: d.orden,
      _dimUuid: d.id, // id real en Supabase — invisible para el resto de la app, solo lo usa el Editor de Contenido
      nombre: d.nombre,
      icono: d.icono,
      acento: d.color,
      objetivo: d.objetivo,
      indicadorObjetivo: { label: d.indicador_label, tipo: d.indicador_tipo, placeholder: d.indicador_placeholder },
      preguntas: pregsRaw
        .filter(p => p.dimension_id === d.id)
        .map(p => ({
          id: p.codigo,
          obligatoria: p.obligatoria,
          cuentaParaPuntaje: p.cuenta_para_puntaje !== false, // por defecto true, salvo que se haya desmarcado explícitamente
          tipo: p.tipo || "escala_1_5",
          opciones: Array.isArray(p.opciones) ? p.opciones : [],
          texto: p.texto,
          criterio: p.criterio,
          evidencia: p.evidencia,
          niveles: (Array.isArray(p.niveles) && p.niveles.length>0) ? p.niveles : ((p.tipo||"escala_1_5")==="escala_1_5" ? ["Nivel 1","Nivel 2","Nivel 3","Nivel 4","Nivel 5"] : []),
        })),
    }));

    // Verificación de integridad mínima: si hay dimensiones creadas pero alguna quedó sin preguntas
    // (estado intermedio anómalo, no debería pasar con el flujo normal del Editor), se trata como error
    // de carga en vez de mostrar datos a medio configurar.
    if (dims.some(d => d.preguntas.length === 0)) return null;

    return dims;
  } catch(e) { console.error("sbGetDimsPrograma error", e); return null; }
}

/* ── Calcula qué se eliminaría (dimensiones completas y/o preguntas sueltas) si se guarda
   "dimsEditados" tal como está. Se usa SOLO para el diálogo de confirmación antes de guardar.
   No escribe nada en Supabase. */
async function sbCalcularCambiosDestructivos(programaId, dimsEditados) {
  try {
    const [rDim, rPreg] = await Promise.all([
      fetch(`${SB_URL}/rest/v1/dimensiones?programa_id=eq.${encodeURIComponent(programaId)}&select=id,nombre`, { headers: sbHeaders }),
      fetch(`${SB_URL}/rest/v1/preguntas?programa_id=eq.${encodeURIComponent(programaId)}&select=codigo,texto,dimension_id`, { headers: sbHeaders }),
    ]);
    if (!rDim.ok || !rPreg.ok) return { dimensiones: [], preguntas: [] };
    const dimsFrescas = await rDim.json();
    const pregsFrescas = await rPreg.json();

    const uuidsEditados = new Set(dimsEditados.map(d => d._dimUuid).filter(Boolean));
    const dimensiones = dimsFrescas.filter(d => !uuidsEditados.has(d.id));
    const uuidsDimEliminadas = new Set(dimensiones.map(d => d.id));

    const codigosPorDim = {};
    dimsEditados.forEach(d => { if (d._dimUuid) codigosPorDim[d._dimUuid] = new Set(d.preguntas.map(p => p.id)); });

    // Preguntas eliminadas dentro de dimensiones que SÍ se conservan
    // (las de dimensiones eliminadas ya están contempladas arriba, no se listan dos veces)
    const preguntas = pregsFrescas.filter(p => {
      if (uuidsDimEliminadas.has(p.dimension_id)) return false;
      const set = codigosPorDim[p.dimension_id];
      return set ? !set.has(p.codigo) : false;
    });

    return { dimensiones, preguntas };
  } catch(e) { return { dimensiones: [], preguntas: [] }; }
}

/* ── Guarda de verdad los cambios del Editor de Contenido en las tablas "dimensiones"/"preguntas" ──
   Estrategia "sincronización completa" emparejando SIEMPRE por "_dimUuid" (id real de Supabase,
   estable aunque se reordene o se agreguen/eliminen dimensiones):
   - Dimensión sin _dimUuid → es nueva → se INSERTA (con el siguiente número de orden disponible).
   - Dimensión con _dimUuid que ya no aparece en dimsEditados → se ELIMINA (sus preguntas se
     eliminan en cascada automáticamente, por la relación en la base de datos).
   - Preguntas: mismo patrón de siempre, emparejadas por "codigo" dentro de cada dimensión.
   Devuelve { ok:true } o { ok:false, error }. Nunca lanza excepción hacia quien la llama. */
async function sbGuardarContenidoDims(programaId, dimsEditados) {
  try {
    const [rDim, rPreg] = await Promise.all([
      fetch(`${SB_URL}/rest/v1/dimensiones?programa_id=eq.${encodeURIComponent(programaId)}&select=id,orden`, { headers: sbHeaders }),
      fetch(`${SB_URL}/rest/v1/preguntas?programa_id=eq.${encodeURIComponent(programaId)}&select=id,codigo,dimension_id`, { headers: sbHeaders }),
    ]);
    if (!rDim.ok || !rPreg.ok) return { ok:false, error:"No se pudo leer el estado actual desde Supabase." };
    const dimsFrescas = await rDim.json();
    const pregsFrescas = await rPreg.json();
    let siguienteOrden = dimsFrescas.reduce((m,d)=>Math.max(m,d.orden||0), 0) + 1;

    // 1) Eliminar dimensiones que ya no están en dimsEditados (el usuario ya confirmó esto)
    const uuidsEditados = new Set(dimsEditados.map(d => d._dimUuid).filter(Boolean));
    for (const dFresca of dimsFrescas) {
      if (!uuidsEditados.has(dFresca.id)) {
        const rDel = await fetch(`${SB_URL}/rest/v1/dimensiones?id=eq.${dFresca.id}`, { method:"DELETE", headers: sbHeaders });
        if (!rDel.ok) return { ok:false, error:"No se pudo eliminar una dimensión." };
      }
    }

    for (const dEditada of dimsEditados) {
      let dimUuid = dEditada._dimUuid;
      let ordenDeEstaDim;

      if (dimUuid) {
        // Dimensión existente: actualizar campos
        const rUpd = await fetch(`${SB_URL}/rest/v1/dimensiones?id=eq.${dimUuid}`, {
          method: "PATCH", headers: sbHeaders,
          body: JSON.stringify({
            nombre: dEditada.nombre, icono: dEditada.icono, color: dEditada.acento,
            objetivo: dEditada.objetivo, indicador_label: dEditada.indicadorObjetivo?.label || "",
          })
        });
        if (!rUpd.ok) return { ok:false, error:`No se pudo actualizar la dimensión "${dEditada.nombre}".` };
        const dFresca = dimsFrescas.find(x => x.id === dimUuid);
        ordenDeEstaDim = dFresca?.orden ?? (siguienteOrden++);
      } else {
        // Dimensión nueva: insertar con el siguiente número de orden disponible
        ordenDeEstaDim = siguienteOrden++;
        const rIns = await fetch(`${SB_URL}/rest/v1/dimensiones`, {
          method: "POST", headers: sbHeaders,
          body: JSON.stringify({
            programa_id: programaId, orden: ordenDeEstaDim,
            nombre: dEditada.nombre, icono: dEditada.icono, color: dEditada.acento,
            objetivo: dEditada.objetivo,
            indicador_label: dEditada.indicadorObjetivo?.label || "",
            indicador_tipo: dEditada.indicadorObjetivo?.tipo || "numero",
            indicador_placeholder: dEditada.indicadorObjetivo?.placeholder || "",
            activo: true,
          })
        });
        if (!rIns.ok) return { ok:false, error:`No se pudo crear la dimensión "${dEditada.nombre}".` };
        const nuevo = (await rIns.json())[0];
        dimUuid = nuevo.id;
      }

      // Preguntas existentes de esta dimensión (según lo recién leído de Supabase)
      const pregsDeEstaDim = pregsFrescas.filter(p => p.dimension_id === dimUuid);
      const codigosExistentes = new Set(pregsDeEstaDim.map(p => p.codigo));
      const codigosEditados = new Set(dEditada.preguntas.map(p => p.id));

      // Actualizar / insertar preguntas
      for (let pi = 0; pi < dEditada.preguntas.length; pi++) {
        const p = dEditada.preguntas[pi];
        const yaExiste = codigosExistentes.has(p.id);
        const tipoPregunta = p.tipo || "escala_1_5";
        const body = {
          texto: p.texto, criterio: p.criterio, evidencia: p.evidencia,
          niveles: tipoPregunta==="escala_1_5" ? p.niveles : null,
          opciones: tipoPregunta==="opcion_multiple" ? (p.opciones||[]) : null,
          tipo: tipoPregunta,
          obligatoria: p.obligatoria !== false,
          // Una pregunta que no es de escala 1-5 nunca puede puntuar (coincide con la restricción de la base de datos)
          cuenta_para_puntaje: tipoPregunta==="escala_1_5" ? (p.cuentaParaPuntaje !== false) : false,
          orden: pi + 1,
        };
        if (yaExiste) {
          const rU = await fetch(`${SB_URL}/rest/v1/preguntas?programa_id=eq.${encodeURIComponent(programaId)}&codigo=eq.${encodeURIComponent(p.id)}`, {
            method: "PATCH", headers: sbHeaders, body: JSON.stringify(body)
          });
          if (!rU.ok) return { ok:false, error:`No se pudo actualizar la pregunta "${p.id}".` };
        } else {
          // Pregunta nueva: se le asigna un código legacy limpio basado en el orden real de su dimensión (ej. 1d, 1e...)
          let letra = 97; // 'a'
          const letrasUsadas = new Set([...codigosExistentes].filter(c => c.startsWith(String(ordenDeEstaDim))).map(c => c.slice(String(ordenDeEstaDim).length)));
          while (letrasUsadas.has(String.fromCharCode(letra)) && letra < 123) letra++;
          const nuevoCodigo = letra < 123 ? `${ordenDeEstaDim}${String.fromCharCode(letra)}` : `${ordenDeEstaDim}n${Date.now()}`;
          codigosExistentes.add(nuevoCodigo);
          const rI = await fetch(`${SB_URL}/rest/v1/preguntas`, {
            method: "POST", headers: sbHeaders,
            body: JSON.stringify({ ...body, codigo: nuevoCodigo, programa_id: programaId, dimension_id: dimUuid })
          });
          if (!rI.ok) return { ok:false, error:`No se pudo crear la pregunta nueva "${p.texto?.slice(0,30)}...".` };
        }
      }

      // Eliminar preguntas que ya no están (el usuario ya confirmó esto antes de llegar aquí)
      const codigosAEliminar = [...codigosExistentes].filter(c => !codigosEditados.has(c) && pregsDeEstaDim.some(p=>p.codigo===c));
      for (const codigo of codigosAEliminar) {
        const rD = await fetch(`${SB_URL}/rest/v1/preguntas?programa_id=eq.${encodeURIComponent(programaId)}&codigo=eq.${encodeURIComponent(codigo)}`, {
          method: "DELETE", headers: sbHeaders
        });
        if (!rD.ok) return { ok:false, error:`No se pudo eliminar la pregunta "${codigo}".` };
      }
    }

    return { ok:true };
  } catch(e) { return { ok:false, error: e?.message || "Error desconocido." }; }
}

/* ── Presencia (reutiliza la misma tabla "proyectos" que ya existe — sin librerías ni tablas nuevas) ──
   Se guarda un registro con id="presencia-v1" cuyo "data" es un array [{id,nombre,actividad,last_seen}, ...].
   Cada usuario activo actualiza su entrada cada 15s; se descartan entradas de más de 45s sin actividad. */
async function actualizarPresencia(sessionId, nombre, actividad) {
  try {
    const actual = await sbGet("presencia-v1");
    const ahora = Date.now();
    const vivos = (Array.isArray(actual) ? actual : []).filter(p => p.id !== sessionId && (ahora - new Date(p.last_seen).getTime()) < 45000);
    const nuevo = [...vivos, { id: sessionId, nombre, actividad: actividad||"", last_seen: new Date().toISOString() }];
    await sbSet("presencia-v1", nuevo);
    return nuevo;
  } catch(e) { return null; }
}
async function leerPresencia() {
  try {
    const data = await sbGet("presencia-v1");
    if (!Array.isArray(data)) return [];
    const ahora = Date.now();
    return data.filter(p => (ahora - new Date(p.last_seen).getTime()) < 45000);
  } catch(e) { return []; }
}
async function salirPresencia(sessionId) {
  try {
    const actual = await sbGet("presencia-v1");
    const nuevo = (Array.isArray(actual) ? actual : []).filter(p => p.id !== sessionId);
    await sbSet("presencia-v1", nuevo);
  } catch(e) { /* best-effort */ }
}

/* ── Modo mantenimiento (misma tabla "proyectos", registro id="mantenimiento-v1") ──
   { activo:bool, activadoPor:nombre, activadoEn:ISOString, expiraEn:ISOString, mensaje:string }
   Se apaga solo (client-side) cuando "ahora" supera expiraEn — no requiere escritura de apagado automático. */
async function leerMantenimiento() {
  try {
    const data = await sbGet("mantenimiento-v1");
    if (!data || typeof data !== "object") return null;
    return data;
  } catch(e) { return null; }
}
async function setMantenimientoRemoto(valor) {
  try { await sbSet("mantenimiento-v1", valor); } catch(e) { /* best-effort */ }
}


/* ═══════════════════════════════════════════
   COLORES CIDERE BIOBÍO
═══════════════════════════════════════════ */
const C = {
  verde:     "#3BAD8A",
  azul:      "#2B7BBF",
  headerBg:  "#1A2E45",
  headerBd:  "#243D57",
  oscuro:    "#1C2B3A",
  gris:      "#637D92",
  grisCl:    "#A8BECF",
  fondo:     "#EEF2F7",
  blanco:    "#FFFFFF",
  borde:     "#D5E1EB",
  cardBg:    "#FFFFFF",
};

/* ═══════════════════════════════════════════
   LOGO CIDERE BIOBÍO — SVG fiel al original
   Verde izquierdo, diagonal gris, azul derecho
═══════════════════════════════════════════ */
/* Logo CIDERE Biobío — imagen real embebida */
const CIDERE_LOGO_B64 = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAB4AAAAQ4CAYAAADo08FDAAC6QklEQVR4nOz9eXMc15Xoa6+dNaEwg5jBSXLbfU7fiHsj3vvZzxc5N7pPt9XWQJHEPI81Ze73D4oyRcu2BhJZSDxPBEVKFslFGUBE1S/32ul//a//FQAAAAAAAAA8fEXdAwAAAAAAAADwaQjAAAAAAAAAAA0hAAMAAAAAAAA0hAAMAAAAAAAA0BACMAAAAAAAAEBDCMAAAAAAAAAADSEAAwAAAAAAADSEAAwAAAAAAADQEAIwAAAAAAAAQEMIwAAAAAAAAAANIQADAAAAAAAANIQADAAAAAAAANAQAjAAAAAAAABAQwjAAAAAAAAAAA0hAAMAAAAAAAA0hAAMAAAAAAAA0BACMAAAAAAAAEBDCMAAAAAAAAAADSEAAwAAAAAAADSEAAwAAAAAAADQEAIwAAAAAAAAQEMIwAAAAAAAAAANIQADAAAAAAAANIQADAAAAAAAANAQAjAAAAAAAABAQwjAAAAAAAAAAA0hAAMAAAAAAAA0hAAMAAAAAAAA0BACMAAAAAAAAEBDCMAAAAAAAAAADSEAAwAAAAAAADSEAAwAAAAAAADQEAIwAAAAAAAAQEMIwAAAAAAAAAANIQADAAAAAAAANIQADAAAAAAAANAQAjAAAAAAAABAQwjAAAAAAAAAAA0hAAMAAAAAAAA0hAAMAAAAAAAA0BACMAAAAAAAAEBDCMAAAAAAAAAADSEAAwAAAAAAADSEAAwAAAAAAADQEAIwAAAAAAAAQEMIwAAAAAAAAAANIQADAAAAAAAANIQADAAAAAAAANAQAjAAAAAAAABAQwjAAAAAAAAAAA0hAAMAAAAAAAA0hAAMAAAAAAAA0BACMAAAAAAAAEBDCMAAAAAAAAAADSEAAwAAAAAAADSEAAwAAAAAAADQEAIwAAAAAAAAQEMIwAAAAAAAAAANIQADAAAAAAAANIQADAAAAAAAANAQAjAAAAAAAABAQwjAAAAAAAAAAA0hAAMAAAAAAAA0hAAMAAAAAAAA0BACMAAAAAAAAEBDCMAAAAAAAAAADSEAAwAAAAAAADSEAAwAAAAAAADQEAIwAAAAAAAAQEMIwAAAAAAAAAANIQADAAAAAAAANIQADAAAAAAAANAQAjAAAAAAAABAQwjAAAAAAAAAAA0hAAMAAAAAAAA0hAAMAAAAAAAA0BACMAAAAAAAAEBDCMAAAAAAAAAADSEAAwAAAAAAADSEAAwAAAAAAADQEAIwAAAAAAAAQEMIwAAAAAAAAAANIQADAAAAAAAANIQADAAAAAAAANAQAjAAAAAAAABAQwjAAAAAAAAAAA0hAAMAAAAAAAA0hAAMAAAAAAAA0BACMAAAAAAAAEBDCMAAAAAAAAAADSEAAwAAAAAAADSEAAwAAAAAAADQEAIwAAAAAAAAQEMIwAAAAAAAAAANIQADAAAAAAAANIQADAAAAAAAANAQAjAAAAAAAABAQwjAAAAAAAAAAA0hAAMAAAAAAAA0hAAMAAAAAAAA0BACMAAAAAAAAEBDCMAAAAAAAAAADSEAAwAAAAAAADSEAAwAAAAAAADQEAIwAAAAAAAAQEMIwAAAAAAAAAANIQADAAAAAAAANIQADAAAAAAAANAQAjAAAAAAAABAQwjAAAAAAAAAAA0hAAMAAAAAAAA0hAAMAAAAAAAA0BACMAAAAAAAAEBDCMAAAAAAAAAADSEAAwAAAAAAADSEAAwAAAAAAADQEAIwAAAAAAAAQEMIwAAAAAAAAAANIQADAAAAAAAANIQADAAAAAAAANAQAjAAAAAAAABAQwjAAAAAAAAAAA0hAAMAAAAAAAA0hAAMAAAAAAAA0BACMAAAAAAAAEBDCMAAAAAAAAAADSEAAwAAAAAAADSEAAwAAAAAAADQEAIwAAAAAAAAQEMIwAAAAAAAAAANIQADAAAAAAAANIQADAAAAAAAANAQAjAAAAAAAABAQwjAAAAAAAAAAA0hAAMAAAAAAAA0hAAMAAAAAAAA0BACMAAAAAAAAEBDCMAAAAAAAAAADSEAAwAAAAAAADSEAAwAAAAAAADQEAIwAAAAAAAAQEMIwAAAAAAAAAANIQADAAAAAAAANIQADAAAAAAAANAQAjAAAAAAAABAQwjAAAAAAAAAAA0hAAMAAAAAAAA0hAAMAAAAAAAA0BACMAAAAAAAAEBDCMAAAAAAAAAADSEAAwAAAAAAADSEAAwAAAAAAADQEAIwAAAAAAAAQEMIwAAAAAAAAAANIQADAAAAAAAANIQADAAAAAAAANAQAjAAAAAAAABAQwjAAAAAAAAAAA0hAAMAAAAAAAA0hAAMAAAAAAAA0BACMAAAAAAAAEBDCMAAAAAAAAAADSEAAwAAAAAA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AAAAAFATAmAAAAAAAACAmhAAAwAAAAAAANSEABgAAAAAAACgJgTAAAAAAAAAADUhAAYAAAAAAACoCQEwAAAAAAAAQE0IgAEAAAAAAABqQgAMAAAAAAAAUBMCYAAAAAAAAICaEAADAAAAAAAA1IQAGAAAAAAAAKAmBMAAAAAAAAAANSEABgAAAAAAAKgJATAAAAAAAABATQiAAQAAAAAAAGpCAAwAAAAAAABQEwJgAAAAAAAAgJoQAAMAAAAAAADUhAAYAAAAAAAAoCYEwAAAAAAAAAA1IQAGAAAAAAAAqAkBMAAAAAAAAEBNCIABAAAAAAAAakIADAAAAAAAAFATAmAAAAAAAACAmhAAAwAAAAAAANSEABgAAAAAAACgJgTAAAAAAAAAADUhAAYAAAAAAACoCQEwAAAAAAAAQE0IgAEAAAAAAABqQgAMAAAAAAAAUBMCYAAAAAAAAICaEAADAAAAAAAA1IQAGAAAAAAAAKAmBMAAAAAAAAAANSEABgAAAAAAAKgJATAAAAAAAABATQiAAQAAAAAAAGpCAAwAAAAAAABQEwJgAAAAAAAAgJoQAAMAAAAAAADUhAAYAAAAAAAAoCYEwAAAAAAAAAA1IQAGAAAAAAAAqAkBMAAAAAAAAEBNCIABAAAAAAAAakIADAAAAAAAAFATAmAAAAAAAACAmhAAAwAAAAAAANSEABgAAAAAAACgJgTAAAAAAAAAADUhAAYAAAAAAACoCQEwAAAAAAAAQE0IgAEAAAAAAABqQgAMAAAAAAAAUBMCYAAAAAAAAICaEAADAAAAAAAA1IQAGAAAAAAAAKAmBMAAAAAAAAAANSEABgAAAAAAAKgJATAAAAAAAABATQiAAQAAAAAAAGpCAAwAAAAAAABQEwJgAAAAAAAAgJoQAAMAAAAAAADUhAAYAAAAAAAAoCYEwAAAAAAAAAA1IQAGAAAAAAAAqAkBMAAAAAAAAEBNCIABAAAAAAAAakIADAAAAAAAAFATAmAAAAAAAACAmhAAAwAAAAAAANSEABgAAAAAAACgJgTAAAAAAAAAADUhAAYAAAAAAACoCQEwAAAAAAAAQE0IgAEAAAAAAABqQgAMAAAAAAAAUBMCYAAAAAAAAICaEAADAAAAAAAA1IQAGAAAAAAAAKAmBMAAAAAAAAAANSEABgAAAAAAAKgJATAAAAAAAABATQiAAQAAAAAAAGpCAAwAAAAAAABQEwJgAAAAAAAAgJoQAAMAAAAAAADUhAAYAAAAAAAAoCYEwAAAAAAAAAA1IQAGAAAAAAAAqAkBMAAAAAAAAEBNCIABAAAAAAAAakIADAAAAAAAAFATAmAAAAAAAACAmhAAAwAAAAAAANSEABgAAAAAAACgJgTAAAAAAAAAADUhAAYAAAAAAACoCQEwAAAAAAAAQE0IgAEAAAAAAABqQgAMAAAAAAAAUBMCYAAAAAAAAICaEAADAAAAAAAA1IQAGAAAAAAAAKAmBMAAAAAAAAAANSEABgAAAAAAAKgJATAAAAAAAABATQiAAQAAAAAAAGpCAAwAAAAAAABQEwJgAAAAAAAAgJoQAAMAAAAAAADUhAAYAAAAAAAAoCYEwAAAAAAAAAA1IQAGAAAAAAAAqAkBMAAAAAAAAEBNCIABAAAAAAAAakIADAAAAAAAAFATAmAAAAAAAACAmhAAAwAAAAAAANSEABgAAAAAAACgJgTAAAAAAAAAADUhAAYAAAAAAACoCQEwAAAAAAAAQE0IgAEAAAAAAABqQgAMAAAAAAAAUBMCYAAAAAAAAICaEAADAAAAAAAA1IQAGAAAAAAAAKAmBMAAAAAAAAAANSEABgAAAAAAAKgJATAAAAAAAABATQiAAQAAAAAAAGpCAAwAAAAAAABQEwJgAAAAAAAAgJoQAAMAAAAAAADUhAAYAAAAAAAAoCYEwAAAAAAAAAA1IQAGAAAAAAAAqAkBMAAAAAAAAEBNCIABAAAAAAAAakIADAAAAAAAAFATAmAAAAAAAACAmhAAAwAAAAAAANSEABgAAAAAAACgJgTAAAAAAAAAADUhAAYAAAAAAACoCQEwAAAAAAAAQE0IgAEAAAAAAABqQgAMAAAAAAAAUBMCYAAAAAAAAICaEAADAAAAAAAA1IQAGAAAAAAAAKAmBMAAAAAAAAAANSEABgAAAAAAAKgJATAAAAAAAABATQiAAQAAAAAAAGpCAAwAAAAAAABQEwJgAAAAAAAAgJoQAAMAAAAAAADUhAAYAAAAAAAAoCYEwAAAAAAAAAA1IQAGAAAAAAAAqAkBMAAAAAAAAEBNCIABAAAAAAAAakIADAAAAAAAAFATAmAAAAAAAACAmhAAAwAAAAAAANSEABgAAAAAAACgJgTAAAAAAAAAADUhAAYAAAAAAACoCQEwAAAAAAAAQE0IgAEAAAAAAABqQgAMAAAAAAAAUBMCYAAAAAAAAICaEAADAAAAAAAA1IQAGAAAAAAAAKAmBMAAAAAAAAAANSEABgAAAAAAAKgJATAAAAAAAABATQiAAQAAAAAAAGpCAAwAAAAAAABQEwJgAAAAAAAAgJoQAAMAAAAAAADUhAAYAAAAAAAAoCYEwAAAAAAAAAA1IQAGAAAAAAAAqAkBMAAAAAAAAEBNCIABAAAAAAAAakIADAAAAAAAAFATAmAAAAAAAACAmhAAAwAAAAAAANSEABgAAAAAAACgJgTAAAAAAAAAADUhAAYAAAAAAACoCQEwAAAAAAAAQE0IgAEAAAAAAABqQgAMAAAAAAAAUBMCYAAAAAAAAICaEAADAAAAAAAA1IQAGAAAAAAAAKAmBMAAAAAAAAAANSEABgAAAAAAAKgJATAAAAAAAABATQiAAQAAAAAAAGpCAAwAAAAAAABQEwJgAAAAAAAAgJoQAAMAAAAAAADUhAAYAAAAAAAAoCYEwAAAAAAAAAA1IQAGAAAAAAAAqAkBMAAAAAAAAEBNCIABAAAAAAAAakIADAAAAAAAAFATAmAAAAAAAACAmhAAAwAAAAAAANSEABgAAAAAAACgJgTAAAAAAAAAADUhAAYAAAAAAACoCQEwAAAAAAAAQE0IgAEAAAAAAABqQgAMAAAAAAAAUBMCYAAAAAAAAICaEAADAAAAAAAA1IQAGAAAAAAAAKAmBMAAAAAAAAAANSEABgAAAAAAAKgJATAAAAAAAABATQiAAQAAAAAAAGpCAAwAAAAAAABQEwJgAAAAAAAAgJoQAAMAAAAAAADUhAAYAAAAAAAAoCYEwAAAAAAAAAA1IQAGAAAAAAAAqAkBMAAAAAAAAEBNCIABAAAAAAAAakIADAAAAAAAAFATAmAAAAAAAACAmhAAAwAAAAAAANSEABgAAAAAAACgJgTAAAAAAAAAADUhAAYAAAAAAACoif+vPTuQAQAAABjkb32PrzQSwAAAAAAAAAATAhgAAAAAAABgQgADAAAAAAAATAhgAAAAAAAAgAkBDAAAAAAAADAhgAEAAAAAAAAmBDAAAAAAAADAhAAGAAAAAAAAmBDAAAAAAAAAABMCGAAAAAAAAGBCAAMAAAAAAABMCGAAAAAAAACACQEMAAAAAAAAMCGAAQAAAAAAACYEMAAAAAAAAMCEAAYAAAAAAACYCE7DLtS3ugPOAAAAAElFTkSuQmCC";

const LogoCidere = ({ height = 44, light = false }) => (
  <img
    src={CIDERE_LOGO_B64}
    alt="CIDERE Biobío"
    style={{ height, objectFit: "contain" }}
  />
);

/* ═══════════════════════════════════════════
   DATA — DIMENSIONES
═══════════════════════════════════════════ */
const DIMS_BASE = [
  { id:1, nombre:"Estratégica y Comercial", icono:"◈", acento:"#2B7BBF",
    objetivo:"Evaluar la gestión estratégica y comercial: planificación, propuesta de valor, capacidades de venta y diversificación de clientes.",
    indicadorObjetivo:{ label:"N° de clientes activos (aprox.)", tipo:"numero", placeholder:"Ej: 8" },
    preguntas:[
      { id:"1a", obligatoria:true, texto:"¿La empresa tiene claramente definida la propuesta de valor que ofrece a sus clientes?", criterio:"Propuesta de valor y posicionamiento", evidencia:"Ej: documento de propuesta de valor, presentación comercial, web o material de ventas.", niveles:["No identifica qué problema resuelve ni qué la diferencia de la competencia.","Tiene una idea general de sus servicios, pero no puede explicar claramente su diferenciación.","Define parcialmente su propuesta de valor y reconoce algunos atributos diferenciadores.","Tiene claramente identificada su propuesta de valor y la comunica de forma consistente.","La propuesta de valor está formalizada, validada por clientes y guía las decisiones comerciales."] },
      { id:"1b", obligatoria:true, texto:"¿La empresa cuenta con un plan comercial o de ventas con metas definidas y acciones concretas?", criterio:"Planificación comercial", evidencia:"Ej: planilla de metas de ventas, presentación de plan comercial, registro de seguimiento.", niveles:["No existe planificación comercial ni metas de ventas.","Tiene objetivos generales de ventas, pero sin documentar ni con acciones definidas.","Posee algunas metas y acciones comerciales, pero sin seguimiento sistemático.","Cuenta con un plan comercial, metas claras y seguimiento periódico de avances.","Dispone de plan formal con indicadores, responsables, seguimiento y ajustes basados en resultados."] },
      { id:"1c", obligatoria:true, texto:"¿Los ingresos de la empresa provienen de una cartera diversificada de clientes?", criterio:"Diversificación y gestión de clientes", evidencia:"Ej: listado de clientes activos con % de participación en ventas.", niveles:["Depende de uno o muy pocos clientes que generan la mayor parte de sus ingresos.","Tiene algunos clientes adicionales, pero mantiene alta dependencia de uno o dos principales.","Posee cartera moderadamente diversificada, aunque existe cierta concentración de ingresos.","Cuenta con cartera diversificada donde ningún cliente representa dependencia crítica.","Tiene cartera ampliamente diversificada, con distintos segmentos y estrategias activas de captación."] },
    ]
  },
  { id:2, nombre:"Operativa y Calidad", icono:"◉", acento:"#3BAD8A",
    objetivo:"Analizar la gestión operativa y de calidad: estandarización de procesos, administración de recursos y mecanismos de control.",
    indicadorObjetivo:{ label:"% de cumplimiento de plazos (aprox.)", tipo:"porcentaje", placeholder:"Ej: 85" },
    preguntas:[
      { id:"2a", obligatoria:true, texto:"¿La empresa cuenta con procedimientos definidos que permiten realizar sus actividades de manera consistente?", criterio:"Estandarización de procesos", evidencia:"Ej: manuales, checklist, instructivos o flujos de proceso documentados.", niveles:["No existen procedimientos definidos; las actividades se realizan de manera improvisada.","Existen prácticas habituales, pero no documentadas ni aplicadas de forma consistente.","Cuenta con procedimientos básicos para algunas actividades clave, aunque su aplicación es irregular.","Tiene procedimientos definidos para la mayoría de sus procesos y son conocidos por el equipo.","Los procedimientos están formalizados, se aplican sistemáticamente y se mejoran continuamente."] },
      { id:"2b", obligatoria:true, texto:"¿La empresa dispone de los recursos necesarios para cumplir oportunamente con los requerimientos de sus clientes?", criterio:"Capacidad operativa y gestión de recursos", evidencia:"Ej: descripción de dotación, inventario de equipos, registro de cumplimiento de plazos.", niveles:["Presenta carencias significativas que afectan frecuentemente su capacidad de respuesta.","Dispone de algunos recursos, pero enfrenta dificultades recurrentes para cumplir plazos.","Generalmente cuenta con recursos suficientes, aunque en períodos de alta demanda presenta limitaciones.","Dispone de recursos suficientes para cumplir adecuadamente con los requerimientos habituales.","Cuenta con recursos adecuados y planifica su disponibilidad para responder al crecimiento."] },
      { id:"2c", obligatoria:true, texto:"¿La empresa realiza controles para asegurar la calidad de sus productos/servicios y el cumplimiento de plazos?", criterio:"Control de calidad y cumplimiento", evidencia:"Ej: registro de no conformidades, planilla de seguimiento de entregas, encuestas a clientes.", niveles:["No realiza controles de calidad ni seguimiento de plazos de entrega.","Los controles se realizan ocasionalmente y de manera reactiva ante problemas.","Existen controles básicos para algunos procesos, aunque no son sistemáticos.","Realiza controles periódicos de calidad y seguimiento de los compromisos con clientes.","Cuenta con mecanismos formales, indicadores, registro de resultados y mejora continua."] },
    ]
  },
  { id:3, nombre:"Financiera y Administrativa", icono:"◇", acento:"#D4920A",
    objetivo:"Determinar el nivel de desarrollo financiero: gestión de flujo de caja, control de costos y conocimiento de rentabilidad.",
    indicadorObjetivo:{ label:"Margen bruto estimado del negocio (%)", tipo:"porcentaje", placeholder:"Ej: 30" },
    preguntas:[
      { id:"3a", obligatoria:true, texto:"¿La empresa registra y monitorea periódicamente sus ingresos, gastos y flujo de caja?", criterio:"Gestión financiera y flujo de caja", evidencia:"Ej: planilla de flujo de caja, sistema contable, balance mensual.", niveles:["No registra ni monitorea ingresos, gastos o flujo de caja.","Lleva registros básicos de manera informal o esporádica, sin analizarlos.","Registra ingresos y gastos de forma regular, pero el seguimiento del flujo es limitado.","Mantiene registros actualizados y monitorea periódicamente para gestionar la operación.","Cuenta con sistema formal de control financiero y utiliza la información para planificar."] },
      { id:"3b", obligatoria:true, texto:"¿La empresa conoce y calcula los costos asociados a sus productos o servicios?", criterio:"Control de costos y costeo", evidencia:"Ej: estructura de costos por servicio/producto, planilla de costeo.", niveles:["No identifica ni calcula los costos de sus productos o servicios.","Tiene estimación general de algunos costos, pero sin cálculo estructurado.","Calcula los principales costos, aunque no considera todos los directos e indirectos.","Conoce y calcula de manera regular los costos asociados a sus productos o servicios.","Cuenta con metodología formal de costeo, actualizada y utilizada para gestionar el negocio."] },
      { id:"3c", obligatoria:true, texto:"¿La empresa conoce la rentabilidad de sus productos/servicios y usa esa información para tomar decisiones?", criterio:"Análisis de rentabilidad y toma de decisiones", evidencia:"Ej: análisis de margen por producto/servicio, informe de rentabilidad.", niveles:["Desconoce si sus productos, servicios o proyectos son rentables.","Tiene percepción general de la rentabilidad, pero sin información concreta que la respalde.","Realiza estimaciones básicas de rentabilidad para algunos productos o servicios.","Conoce la rentabilidad de sus principales líneas y la considera en la toma de decisiones.","Gestiona activamente la rentabilidad con análisis periódicos y decisiones estratégicas basadas en datos."] },
    ]
  },
  { id:4, nombre:"Personas y Cultura", icono:"◎", acento:"#9B59B6",
    objetivo:"Diagnosticar la gestión de personas y cultura organizacional: estructura, liderazgo, comunicación y cumplimiento laboral.",
    indicadorObjetivo:{ label:"N° de personas en la empresa (dotación total)", tipo:"numero", placeholder:"Ej: 12" },
    preguntas:[
      { id:"4a", obligatoria:true, texto:"¿Existen roles y responsabilidades claramente definidos para quienes participan en la operación?", criterio:"Organización y gestión de personas", evidencia:"Ej: organigrama, descripción de cargos, contrato con funciones definidas.", niveles:["No existen roles definidos; las tareas se asignan de manera informal y generan confusión.","Algunas responsabilidades son conocidas, pero no claramente definidas ni comunicadas.","Existen roles identificados para las principales funciones, aunque persisten áreas de ambigüedad.","Los roles y responsabilidades están claramente definidos y son comprendidos por el equipo.","Los roles están formalizados, revisados periódicamente y contribuyen a una gestión eficiente."] },
      { id:"4b", obligatoria:true, texto:"¿La comunicación interna es efectiva y permite coordinar actividades y resolver problemas oportunamente?", criterio:"Liderazgo y comunicación interna", evidencia:"Ej: descripción de canales de comunicación, reuniones periódicas, herramientas usadas.", niveles:["La comunicación es escasa o deficiente, afectando la coordinación.","Existe comunicación ocasional, pero frecuentemente se producen malentendidos.","La comunicación permite coordinar actividades habituales, aunque presenta dificultades en situaciones complejas.","La comunicación es fluida y facilita la coordinación y resolución de problemas.","Existen mecanismos formales e informales que favorecen la colaboración y toma de decisiones oportuna."] },
      { id:"4c", obligatoria:true, texto:"¿La empresa cumple con las obligaciones laborales y promueve el desarrollo de competencias de su equipo?", criterio:"Cumplimiento laboral y desarrollo de competencias", evidencia:"Ej: contratos firmados, liquidaciones, registro de capacitaciones realizadas en el último año.", niveles:["No cumple o desconoce las principales obligaciones laborales y no desarrolla a su equipo.","Cumple parcialmente con obligaciones laborales; las capacitaciones son ocasionales o inexistentes.","Cumple con obligaciones laborales básicas y realiza algunas acciones de capacitación cuando surge la necesidad.","Cumple adecuadamente con obligaciones laborales y promueve regularmente el desarrollo de competencias.","Cumple plenamente y cuenta con estrategia de formación continua alineada a los objetivos del negocio."] },
    ]
  },
  { id:5, nombre:"Sostenibilidad", icono:"◐", acento:"#16A085",
    objetivo:"Evaluar la incorporación de prácticas de sostenibilidad: seguridad, gestión ambiental y responsabilidad social.",
    indicadorObjetivo:{ label:"N° de accidentes laborales en el último año", tipo:"numero", placeholder:"Ej: 0" },
    preguntas:[
      { id:"5a", obligatoria:true, texto:"¿La empresa implementa medidas para resguardar la seguridad y salud de las personas en sus operaciones?", criterio:"Seguridad y salud ocupacional", evidencia:"Ej: reglamento interno, charlas de seguridad, registro de accidentes, EPP disponibles.", niveles:["No existen medidas de seguridad ni acciones orientadas a prevenir accidentes o riesgos.","Existen algunas medidas básicas de seguridad, pero son informales o inconsistentes.","Implementa medidas preventivas para actividades de mayor riesgo, aunque sin gestión sistemática.","Cuenta con prácticas regulares de seguridad y salud que son conocidas y aplicadas por el equipo.","Gestiona activamente la seguridad mediante procedimientos, capacitaciones, seguimiento y mejora continua."] },
      { id:"5b", obligatoria:true, texto:"¿La empresa desarrolla prácticas para reducir su impacto ambiental?", criterio:"Gestión ambiental", evidencia:"Ej: registro de residuos generados y su disposición, acciones de ahorro energético o de agua.", niveles:["No realiza acciones para gestionar o reducir sus impactos ambientales.","Realiza algunas acciones aisladas, sin planificación ni seguimiento.","Implementa prácticas ambientales básicas como reciclaje o ahorro de recursos en algunas áreas.","Desarrolla de manera regular acciones para reducir impactos y promover el uso eficiente de recursos.","Cuenta con gestión ambiental integrada al negocio, con metas, seguimiento y mejora continua."] },
      { id:"5c", obligatoria:true, texto:"¿La empresa incorpora criterios de sostenibilidad y responsabilidad social en sus actividades?", criterio:"Responsabilidad social empresarial", evidencia:"Ej: políticas escritas, reporte de sostenibilidad, acciones con comunidad o proveedores.", niveles:["No considera aspectos sociales, ambientales o de sostenibilidad en sus decisiones.","Reconoce la importancia de la sostenibilidad, pero no desarrolla acciones concretas.","Considera algunos criterios de sostenibilidad en determinadas actividades o decisiones.","Integra criterios de sostenibilidad en la gestión y en la relación con clientes, trabajadores y comunidad.","La sostenibilidad forma parte de su estrategia, orientando decisiones y procesos de mejora continua."] },
    ]
  },
  { id:6, nombre:"Digitalización", icono:"◫", acento:"#E74C3C",
    objetivo:"Identificar el nivel de digitalización: uso de herramientas digitales, sistemas de gestión y tecnologías para la competitividad.",
    indicadorObjetivo:{ label:"N° de herramientas digitales que usa activamente", tipo:"numero", placeholder:"Ej: 4" },
    preguntas:[
      { id:"6a", obligatoria:true, texto:"¿La empresa utiliza herramientas digitales para apoyar la gestión de operaciones, ventas, finanzas o relación con clientes?", criterio:"Uso de herramientas digitales en la gestión", evidencia:"Ej: nombre y descripción de las herramientas digitales que utiliza actualmente.", niveles:["No utiliza herramientas digitales para gestionar sus actividades.","Utiliza herramientas básicas de forma limitada (WhatsApp, redes sociales) sin apoyar la gestión.","Utiliza algunas herramientas digitales para áreas específicas como ventas o finanzas.","Utiliza regularmente herramientas digitales en distintas áreas, facilitando seguimiento y gestión.","Integra herramientas digitales de manera estratégica en todas las áreas clave del negocio."] },
      { id:"6b", obligatoria:true, texto:"¿La información relevante de la empresa está organizada y gestionada mediante registros o sistemas digitales?", criterio:"Digitalización de procesos e información", evidencia:"Ej: descripción de cómo registra y almacena información clave (clientes, contratos, inventario).", niveles:["La información no se registra o se encuentra dispersa y difícil de acceder.","Existen algunos registros digitales, pero son incompletos, desactualizados o poco organizados.","Mantiene registros digitales para información relevante, aunque con limitaciones en actualización.","La información clave está organizada, actualizada y accesible mediante registros o sistemas digitales.","Cuenta con sistemas digitales para gestionar, respaldar y analizar información para tomar decisiones."] },
      { id:"6c", obligatoria:true, texto:"¿La empresa incorpora tecnologías o herramientas digitales que mejoran su productividad y competitividad?", criterio:"Adopción tecnológica para productividad", evidencia:"Ej: software especializado, automatizaciones, plataformas de gestión de proyectos o clientes.", niveles:["No utiliza tecnologías digitales para mejorar sus procesos.","Ha incorporado algunas herramientas digitales básicas con impacto limitado en la productividad.","Utiliza tecnologías que mejoran la eficiencia en algunas áreas o procesos específicos.","Integra tecnologías que aumentan la productividad en la mayoría de sus áreas operativas.","Lidera en adopción tecnológica con automatizaciones y sistemas que generan ventajas competitivas claras."] },
    ]
  },
];

const NV_CFG = [
  { label:"Crítico",       color:"#E74C3C" },
  { label:"Inicial",       color:"#E67E22" },
  { label:"En Desarrollo", color:"#D4AC0D" },
  { label:"Consolidado",   color:"#3BAD8A" },
  { label:"Avanzado",      color:"#2B7BBF" },
];
const getNivel   = (p) => p<2?NV_CFG[0]:p<3?NV_CFG[1]:p<4?NV_CFG[2]:p<4.5?NV_CFG[3]:NV_CFG[4];
const calcBrecha = (e,s) => !e||!s||e>=5?null:Math.max(0,Math.min(100,((s-e)/(5-e))*100));
const pglobal    = (dims,src) => { const v=dims.map(d=>{const ps=d.preguntas.filter(p=>p.cuentaParaPuntaje!==false).map(p=>src[p.id]).filter(x=>typeof x==="number");return ps.length?ps.reduce((a,b)=>a+b,0)/ps.length:null;}).filter(x=>x!==null);return v.length?v.reduce((a,b)=>a+b,0)/v.length:null; };
const pdim       = (d,src)    => { const v=d.preguntas.filter(p=>p.cuentaParaPuntaje!==false).map(p=>src[p.id]).filter(x=>typeof x==="number");return v.length?v.reduce((a,b)=>a+b,0)/v.length:null; };

/* ── Conversión escala 1-5 → % (1→0%, 5→100%) ── */
const a5to100 = (v) => v===null||v===undefined ? null : Math.round(((v-1)/4)*100);
/* Los puntajes se muestran como número (ej. 3.7, o 2.87 en promedios), igual que en la planilla Indicadores DPL — nunca en porcentaje. a5to100 queda solo para anchos de barra y umbrales internos. */
const fmtPunt = (v, dec=1) => (v===null||v===undefined||Number.isNaN(v)) ? "—" : (Math.round(v*Math.pow(10,dec))/Math.pow(10,dec)).toFixed(dec);
const fmtVar  = (d, dec=2) => (d===null||d===undefined||Number.isNaN(d)) ? "" : ((Math.round(d*Math.pow(10,dec))/Math.pow(10,dec))>=0?"+":"") + (Math.round(d*Math.pow(10,dec))/Math.pow(10,dec)).toFixed(dec);

/* ── Interpretación automática (fortalezas / brechas / prioridades) ── */
function generarInterpretacion(dims, datos) {
  const filas = dims.map(d => ({ d, prom: pdim(d, datos) })).filter(x=>x.prom!==null);
  if (filas.length === 0) return null;
  const ordenado = [...filas].sort((a,b)=>b.prom-a.prom);
  const fortalezas = ordenado.slice(0, 2).filter(x=>x.prom>=3);
  const brechas = [...ordenado].reverse().slice(0, 2).filter(x=>x.prom<3.5);
  const prioritarias = [...ordenado].reverse().slice(0, 2);
  const pgGlobal = filas.reduce((a,x)=>a+x.prom,0)/filas.length;
  const nivelGlobal = getNivel(pgGlobal);
  const fList = fortalezas.length ? fortalezas : [ordenado[0]];
  const bList = brechas.length ? brechas : [ordenado[ordenado.length-1]];
  const peor = ordenado[ordenado.length-1];
  const otrasBrechas = bList.filter(f => f.d !== peor.d);
  const narrativa = `La empresa alcanza un nivel de madurez "${nivelGlobal.label}" (puntaje ${fmtPunt(pgGlobal,2)}). Su desempeño es más sólido en ${fList.map(f=>f.d.nombre).join(" y ")}, lo que constituye una base sobre la cual apoyar el trabajo de mentoría. La principal prioridad de atención es ${peor.d.nombre} (${fmtPunt(peor.prom)})${otrasBrechas.length?`, seguida de ${otrasBrechas.map(f=>f.d.nombre).join(" y ")}`:""}. Al estar las distintas áreas de la empresa interrelacionadas, es probable que estas brechas estén afectando también su desempeño general, por lo que se recomienda abordarlas de forma conjunta durante el programa.`;
  return {
    fortalezas: fList,
    brechas: bList,
    prioritarias,
    mejor: ordenado[0],
    peor,
    narrativa,
    pgGlobal,
    nivelGlobal,
  };
}

/* ── Texto de conclusión automática para comparación ── */
function generarConclusion(dims, datosE, datosS, nombreEmpresa) {
  const pgE = pglobal(dims, datosE);
  const pgS = pglobal(dims, datosS);
  if (pgE===null || pgS===null) return "";
  const deltaPct = a5to100(pgS) - a5to100(pgE); // en puntos porcentuales, solo para decidir la tendencia
  const brechaG = calcBrecha(pgE, pgS);
  const porDim = dims.map(d => {
    const pe = pdim(d, datosE); const ps = pdim(d, datosS);
    return { d, pe, ps, delta: (pe!==null&&ps!==null)?ps-pe:null };
  }).filter(x=>x.delta!==null);
  const mejorAvance = [...porDim].sort((a,b)=>b.delta-a.delta)[0];
  const tendencia = deltaPct > 5 ? "una evolución positiva" : deltaPct < -5 ? "un retroceso" : "una evolución estable";
  let txt = `${nombreEmpresa||"La empresa"} mostró ${tendencia} durante el programa, pasando de ${fmtPunt(pgE,2)} a ${fmtPunt(pgS,2)} en su puntaje general`;
  if (brechaG !== null) txt += `, cerrando un ${brechaG.toFixed(0)}% de la brecha respecto a su línea base`;
  txt += ". ";
  if (mejorAvance && mejorAvance.delta > 0.3) {
    txt += `El mayor avance se observó en ${mejorAvance.d.nombre} (+${(mejorAvance.delta).toFixed(2)}). `;
  }
  const retrocesos = porDim.filter(x=>x.delta < -0.2);
  if (retrocesos.length > 0) {
    txt += `Se identificaron retrocesos en ${retrocesos.map(x=>x.d.nombre).join(", ")}, que requieren atención. `;
  }
  return txt;
}

/* ── RADAR SVG ── */
function RadarChart({ dims, series, size=280 }) {
  // series: [{ data: {dimId: valor1a5}, color, label }]
  const cx = size/2, cy = size/2, r = size*0.36;
  const n = dims.length;
  const angleFor = (i) => (Math.PI*2*i)/n - Math.PI/2;

  const gridLevels = [0.2,0.4,0.6,0.8,1.0];
  const axisPts = dims.map((d,i) => {
    const a = angleFor(i);
    return { x: cx + r*Math.cos(a), y: cy + r*Math.sin(a), lx: cx+(r+30)*Math.cos(a), ly: cy+(r+30)*Math.sin(a), label: d.nombre, icono: d.icono };
  });

  return (
    <svg viewBox={`0 0 ${size} ${size}`} style={{ width:"100%", maxWidth:size }}>
      {gridLevels.map(level => {
        const pts = dims.map((_,i)=>{ const a=angleFor(i); return `${cx+r*level*Math.cos(a)},${cy+r*level*Math.sin(a)}`; }).join(" ");
        return <polygon key={level} points={pts} fill="none" stroke={C.borde} strokeWidth="1" strokeDasharray={level<1?"3,3":"none"}/>;
      })}
      {dims.map((_,i)=>{ const a=angleFor(i); return <line key={i} x1={cx} y1={cy} x2={cx+r*Math.cos(a)} y2={cy+r*Math.sin(a)} stroke={C.borde} strokeWidth="1"/>; })}

      {series.map((s, si) => {
        const pts = dims.map((d,i)=>{
          const val = pdim(d, s.data || {});
          const ratio = val!==null ? (val-1)/4 : 0;
          const a = angleFor(i);
          return { x: cx+r*ratio*Math.cos(a), y: cy+r*ratio*Math.sin(a), val };
        });
        return (
          <g key={si}>
            <polygon points={pts.map(p=>`${p.x},${p.y}`).join(" ")} fill={s.color+"30"} stroke={s.color} strokeWidth="2.5"/>
            {pts.map((p,i)=><circle key={i} cx={p.x} cy={p.y} r={3.5} fill={s.color}/>)}
          </g>
        );
      })}

      {axisPts.map((p,i)=>(
        <text key={i} x={p.lx} y={p.ly} textAnchor="middle" dominantBaseline="middle" fontSize="9.5" fill={C.gris} fontFamily="'Segoe UI',sans-serif" fontWeight="600">
          D{i+1}
        </text>
      ))}
    </svg>
  );
}



/* ═══════════════════════════════════════════
   PANTALLA LOGIN
═══════════════════════════════════════════ */
function PantallaLogin({ onOk, onOkExterno, proyectos, cargando }) {
  const [pw, setPw] = useState("");
  const [err, setErr] = useState(false);
  const [shake, setShake] = useState(false);
  const check = () => {
    if (cargando) { setErr(true); return; }
    if (pw === "Cidere123") { onOk(); return; }
    const prog = (proyectos||[]).find(p => p.passwordExterna && p.passwordExterna === pw);
    if (prog) { onOkExterno(prog); return; }
    setErr(true); setPw(""); setShake(true); setTimeout(()=>setShake(false),500);
  };
  return (
    <div style={{ minHeight:"100vh", background:C.headerBg, display:"flex", alignItems:"center", justifyContent:"center", padding:24 }}>
      <div style={{ width:"100%", maxWidth:420, transform:shake?"translateX(-6px)":"none", transition:"transform 0.1s" }}>
        {/* Logo centrado arriba */}
        <div style={{ display:"flex", justifyContent:"center", alignItems:"center", paddingTop:56, paddingBottom:32 }}>
          <LogoCidere height={150} />
        </div>
        {/* Card */}
        <div style={{ background:"rgba(255,255,255,0.06)", border:"1px solid rgba(255,255,255,0.1)", borderRadius:20, padding:"36px 40px" }}>
          <h2 style={{ fontSize:22, fontWeight:800, color:"#fff", margin:"0 0 8px 0", textAlign:"center" }}>Portal de Acceso</h2>
          <p style={{ fontSize:13, color:"rgba(255,255,255,0.5)", textAlign:"center", margin:"0 0 28px 0", lineHeight:1.7 }}>Sistema de Diagnóstico de Capacidades<br/>Programa Proveedores Locales</p>
          <label style={{ display:"block", fontSize:11, fontWeight:700, color:"rgba(255,255,255,0.5)", textTransform:"uppercase", letterSpacing:1, marginBottom:8 }}>Contraseña de acceso</label>
          <p style={{ fontSize:11, color:"rgba(255,255,255,0.35)", margin:"-4px 0 8px 0" }}>Usa tu contraseña de equipo, o la contraseña de acceso externo de tu programa.</p>
          <input type="password" value={pw} onChange={e=>{setPw(e.target.value);setErr(false);}} onKeyDown={e=>e.key==="Enter"&&check()} placeholder="••••••••••"
            style={{ width:"100%", padding:"13px 16px", border:`2px solid ${err?"#E74C3C":"rgba(255,255,255,0.15)"}`, borderRadius:10, fontSize:15, outline:"none", boxSizing:"border-box", background:"rgba(255,255,255,0.08)", color:"#fff", marginBottom:err?8:20 }} />
          {err && <p style={{ fontSize:12, color:"#E74C3C", margin:"0 0 16px 0" }}>{cargando ? "Todavía estamos cargando los datos — espera un segundo e inténtalo de nuevo." : "Contraseña incorrecta. Inténtalo de nuevo."}</p>}
          <button onClick={check} style={{ width:"100%", padding:"14px", background:cargando?"rgba(255,255,255,0.15)":`linear-gradient(135deg,${C.verde},${C.azul})`, border:"none", borderRadius:10, color:"#fff", fontSize:15, fontWeight:700, cursor:"pointer", letterSpacing:0.5 }}>
            {cargando ? "Cargando…" : "Ingresar →"}
          </button>
        </div>
        <p style={{ color:"rgba(255,255,255,0.2)", fontSize:12, textAlign:"center", marginTop:24 }}>CIDERE Biobío © {new Date().getFullYear()}</p>
      </div>
    </div>
  );
}

/* ═══════════════════════════════════════════
   MODAL GENÉRICO
═══════════════════════════════════════════ */
function Modal({ onClose, children, width=480 }) {
  return (
    <div style={{ position:"fixed", inset:0, background:"rgba(10,20,30,0.65)", zIndex:500, display:"flex", alignItems:"center", justifyContent:"center", padding:16 }} onClick={onClose}>
      <div style={{ background:C.blanco, borderRadius:18, padding:32, width:"100%", maxWidth:width, boxShadow:"0 24px 72px rgba(0,0,0,0.35)" }} onClick={e=>e.stopPropagation()}>
        {children}
      </div>
    </div>
  );
}

/* Lee un archivo de imagen y lo devuelve como data URL pequeño (PNG con transparencia).
   Queda guardado dentro del programa, así el logo no depende de ningún sitio externo (que puede bloquear el PDF). */
function leerLogoComoDataUrl(file) {
  return new Promise((resolve, reject) => {
    if (!file || !/^image\//.test(file.type)) { reject(new Error("El archivo debe ser una imagen (PNG, JPG o SVG).")); return; }
    const lector = new FileReader();
    lector.onerror = () => reject(new Error("No se pudo leer el archivo."));
    lector.onload = () => {
      const img = new Image();
      img.onerror = () => reject(new Error("No se pudo abrir la imagen."));
      img.onload = () => {
        const iw = img.naturalWidth || 300, ih = img.naturalHeight || 100;
        const escala = Math.min(1, 600 / iw, 200 / ih);
        const w = Math.max(1, Math.round(iw * escala)), h = Math.max(1, Math.round(ih * escala));
        const canvas = document.createElement("canvas");
        canvas.width = w; canvas.height = h;
        canvas.getContext("2d").drawImage(img, 0, 0, w, h);
        resolve(canvas.toDataURL("image/png"));
      };
      img.src = lector.result;
    };
    lector.readAsDataURL(file);
  });
}

/* ═══════════════════════════════════════════
   BASE DE EMPRESAS (tabla global, todos los programas)
═══════════════════════════════════════════ */
function PantallaBaseEmpresas({ onVolver, programaId, programaNombre }) {
  const [empresas, setEmpresas] = useState([]);
  const [cargando, setCargando] = useState(true);
  const [busqueda, setBusqueda] = useState("");
  const [editando, setEditando] = useState(null); // objeto empresa o {} para nueva
  const [guardando, setGuardando] = useState(false);
  const [importando, setImportando] = useState(false);
  const [resultadoImport, setResultadoImport] = useState(null);
  const fileInputRef = useRef(null);

  const recargar = async () => { setCargando(true); setEmpresas(await sbGetEmpresas(programaId)); setCargando(false); };
  useEffect(() => { recargar(); }, [programaId]);

  const filtradas = empresas.filter(e => {
    const q = busqueda.trim().toLowerCase();
    if (!q) return true;
    return (e.nombre||"").toLowerCase().includes(q) || (e.rut||"").toLowerCase().includes(q);
  });

  const abrirNueva = () => setEditando({ rut:"", nombre:"", pais:"Chile", region:"", comuna:"", rubro:"", tamano:"", representante:"", facturacion_total:"", accidentes_laborales:"" });

  const guardar = async () => {
    if (!editando.rut?.trim()) { window.alert("El RUT es obligatorio."); return; }
    if (!editando.nombre?.trim()) { window.alert("El nombre es obligatorio."); return; }
    setGuardando(true);
    const res = await sbGuardarEmpresa(editando, programaId);
    setGuardando(false);
    if (res.ok) { setEditando(null); recargar(); }
    else window.alert("Error al guardar: " + (res.error||"desconocido"));
  };

  const eliminar = async (rut, nombre) => {
    if (!window.confirm(`¿Eliminar "${nombre}" (${rut}) de la base de empresas de ${programaNombre||"este programa"}? Esto no afecta diagnósticos ya guardados.`)) return;
    const res = await sbEliminarEmpresa(rut, programaId);
    if (res.ok) recargar();
    else window.alert("Error al eliminar.");
  };

  const manejarArchivo = async (file) => {
    if (!file) return;
    setImportando(true);
    setResultadoImport(null);
    try {
      await cargarLibExcel();
      const buf = await file.arrayBuffer();
      const wb = window.XLSX.read(buf, { type: "array" });
      const hoja = wb.Sheets[wb.SheetNames[0]];
      const filas = window.XLSX.utils.sheet_to_json(hoja, { defval: "" });

      const normKey = (k) => k.toString().trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/[^a-z0-9]/g,"");
      const mapaCampos = {
        rut: ["rut","identificaciontributaria","identificaciontributariarutcnpjrfcruc"],
        nombre: ["nombre","empresa","nombredelaempresa","razonsocial"],
        pais: ["pais"],
        region: ["region"],
        comuna: ["comuna"],
        rubro: ["rubro","girocomercial","macrocategoria"],
        tamano: ["tamano","tamanodelaempresa","tamanodelaempresasegunfacturacion"],
        representante: ["representante","nombrecompletoparticipante1","participante1"],
        facturacion_total: ["facturaciontotal","facturacion"],
        accidentes_laborales: ["accidenteslaborales","naccidenteslaboralesultimoano","accidenteslaboralesultimoano"],
      };

      // El rubro se normaliza con la misma función normalizarRubro() que usa el resto de la app
      // (Dashboard, autocompletado, etc.) — así nunca queda desincronizado.
      // Normaliza el tamaño libre del Excel contra la lista oficial (ej. "Micro" → "Microempresa")
      const normalizarTamano = (texto) => {
        const t = normKey(texto);
        if (!t) return "";
        const match = TAMANO_OPCIONES.find(o => normKey(o)===t || normKey(o).startsWith(t) || t.startsWith(normKey(o)));
        return match || texto;
      };
      // Normaliza la región libre del Excel contra la lista oficial de las 16 regiones de Chile
      const normalizarRegion = (texto) => {
        const t = normKey(texto);
        if (!t) return "";
        const match = REGIONES_CHILE.find(o => normKey(o)===t || normKey(o).includes(t) || t.includes(normKey(o)));
        return match || texto;
      };

      const empresasImport = filas.map(fila => {
        const filaNorm = {};
        Object.keys(fila).forEach(k => { filaNorm[normKey(k)] = fila[k]; });
        const obj = {};
        Object.entries(mapaCampos).forEach(([campo, alias]) => {
          const key = alias.find(a => filaNorm[a] !== undefined && filaNorm[a] !== "");
          if (key) obj[campo] = String(filaNorm[key]).trim(); // solo se incluye si el archivo trae ese dato —
        });                                                     // así nunca se borra lo que ya había guardado
        if (obj.rubro) obj.rubro = normalizarRubro(obj.rubro);
        if (obj.tamano) obj.tamano = normalizarTamano(obj.tamano);
        if (obj.region) obj.region = normalizarRegion(obj.region);
        return obj;
      }).filter(e => e.rut);

      if (empresasImport.length === 0) {
        setResultadoImport({ ok:false, msg:"No se encontraron filas con una columna de RUT reconocible. Revisa que el archivo tenga una columna llamada RUT (o 'Identificación Tributaria')." });
        setImportando(false);
        return;
      }

      const res = await sbImportarEmpresas(empresasImport, programaId);
      if (res.ok) {
        setResultadoImport({ ok:true, msg:`✓ Se importaron/actualizaron ${res.total} empresas.` + (res.errores ? ` (${res.errores.length} fila(s) con error: ${res.errores.slice(0,3).join(" | ")}${res.errores.length>3?"…":""})` : "") });
        recargar();
      } else {
        setResultadoImport({ ok:false, msg:"Error al importar: " + (res.error||"desconocido") });
      }
    } catch(e) {
      setResultadoImport({ ok:false, msg:"Error al leer el archivo: " + (e?.message||"desconocido") });
    } finally {
      setImportando(false);
      if (fileInputRef.current) fileInputRef.current.value = "";
    }
  };

  const campo = (label, key, placeholder="") => (
    <div>
      <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>{label}</label>
      <input value={editando[key]||""} onChange={e=>setEditando(p=>({...p,[key]:e.target.value}))} placeholder={placeholder}
        style={{ width:"100%", padding:"9px 12px", background:C.fondo, border:`1px solid ${C.borde}`, borderRadius:8, color:C.oscuro, fontSize:13, outline:"none", boxSizing:"border-box" }} />
    </div>
  );

  const campoSelect = (label, key, opciones) => (
    <div>
      <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>{label}</label>
      <select value={editando[key]||""} onChange={e=>setEditando(p=>({...p,[key]:e.target.value}))}
        style={{ width:"100%", padding:"9px 12px", background:C.fondo, border:`1px solid ${C.borde}`, borderRadius:8, color:editando[key]?C.oscuro:C.grisCl, fontSize:13, outline:"none", boxSizing:"border-box", cursor:"pointer" }}>
        <option value="">Selecciona…</option>
        {opciones.map(op=><option key={op} value={op}>{op}</option>)}
      </select>
    </div>
  );

  return (
    <div style={{ flex:1, padding:"36px 40px", overflowY:"auto" }}>
      <div style={{ maxWidth:1100, margin:"0 auto" }}>
        <div style={{ display:"flex", alignItems:"center", gap:12, marginBottom:8 }}>
          <button onClick={onVolver} style={{ padding:"7px 9px", background:"transparent", border:"none", color:C.gris, fontSize:14, cursor:"pointer" }}>← Volver</button>
        </div>
        <div style={{ display:"flex", alignItems:"flex-end", justifyContent:"space-between", marginBottom:24, flexWrap:"wrap", gap:12 }}>
          <div>
            <div style={{ fontSize:11, color:C.gris, letterSpacing:2, textTransform:"uppercase", marginBottom:4 }}>Programa {programaNombre||""}</div>
            <h1 style={{ fontSize:26, fontWeight:800, color:C.oscuro, margin:0 }}>Base de Empresas</h1>
            <p style={{ fontSize:13, color:C.gris, margin:"6px 0 0 0" }}>{empresas.length} empresa{empresas.length!==1?"s":""} registrada{empresas.length!==1?"s":""}. Se usa para autocompletar el RUT en los diagnósticos.</p>
          </div>
          <div style={{ display:"flex", gap:8 }}>
            <input ref={fileInputRef} type="file" accept=".xlsx,.xls,.csv" style={{ display:"none" }} onChange={e=>manejarArchivo(e.target.files?.[0])} />
            <button onClick={()=>fileInputRef.current?.click()} disabled={importando} style={{ padding:"10px 18px", background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:10, color:C.gris, fontSize:13, fontWeight:700, cursor:importando?"wait":"pointer" }}>{importando?"Importando…":"📥 Importar Excel"}</button>
            <button onClick={abrirNueva} style={{ padding:"10px 22px", background:`linear-gradient(135deg,${C.verde},${C.azul})`, border:"none", borderRadius:10, color:"#fff", fontSize:13, fontWeight:700, cursor:"pointer", whiteSpace:"nowrap" }}>+ Agregar empresa</button>
          </div>
        </div>

        {resultadoImport && (
          <div style={{ background:resultadoImport.ok?"#EAF7F2":"#FFF0F0", border:`1px solid ${resultadoImport.ok?"#C5EAD8":"#fcc"}`, borderRadius:10, padding:"12px 16px", marginBottom:16, fontSize:13, color:resultadoImport.ok?"#16A085":"#E74C3C" }}>
            {resultadoImport.msg}
          </div>
        )}

        <input value={busqueda} onChange={e=>setBusqueda(e.target.value)} placeholder="Buscar por RUT o nombre..."
          style={{ width:"100%", padding:"11px 16px", background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:10, color:C.oscuro, fontSize:14, outline:"none", boxSizing:"border-box", marginBottom:18 }} />

        {cargando ? (
          <div style={{ textAlign:"center", padding:60, color:C.gris }}>Cargando…</div>
        ) : filtradas.length === 0 ? (
          <div style={{ background:C.blanco, border:`2px dashed ${C.borde}`, borderRadius:16, padding:48, textAlign:"center" }}>
            <div style={{ fontSize:36, marginBottom:8 }}>🏢</div>
            <div style={{ color:C.gris, fontSize:14 }}>{empresas.length===0 ? "Sin empresas registradas todavía." : "Sin resultados para tu búsqueda."}</div>
          </div>
        ) : (
          <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:12, overflow:"hidden", overflowX:"auto" }}>
            <table style={{ width:"100%", borderCollapse:"collapse", fontSize:13 }}>
              <thead>
                <tr style={{ background:C.fondo }}>
                  {["RUT","Empresa","Región","Comuna","Macrocategoría","Tamaño","Facturación total","Accidentes",""].map(h=>(
                    <th key={h} style={{ textAlign:"left", padding:"10px 14px", color:C.gris, fontWeight:700, fontSize:11, textTransform:"uppercase", whiteSpace:"nowrap" }}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {filtradas.map(e => (
                  <tr key={e.rut} style={{ borderTop:`1px solid ${C.borde}` }}>
                    <td style={{ padding:"10px 14px", fontFamily:"monospace", whiteSpace:"nowrap" }}>{e.rut}</td>
                    <td style={{ padding:"10px 14px", fontWeight:600, whiteSpace:"nowrap" }}>{e.nombre}</td>
                    <td style={{ padding:"10px 14px", color:C.gris, whiteSpace:"nowrap" }}>{e.region||"—"}</td>
                    <td style={{ padding:"10px 14px", color:C.gris, whiteSpace:"nowrap" }}>{e.comuna||"—"}</td>
                    <td style={{ padding:"10px 14px", color:C.gris, whiteSpace:"nowrap" }}>{e.rubro||"—"}</td>
                    <td style={{ padding:"10px 14px", whiteSpace:"nowrap" }}>{e.tamano||"—"}</td>
                    <td style={{ padding:"10px 14px", textAlign:"right", color:C.grisCl, whiteSpace:"nowrap" }}>{e.facturacion_total||"—"}</td>
                    <td style={{ padding:"10px 14px", textAlign:"right", color:C.grisCl, whiteSpace:"nowrap" }}>{e.accidentes_laborales||"—"}</td>
                    <td style={{ padding:"10px 14px", textAlign:"right", whiteSpace:"nowrap" }}>
                      <button onClick={()=>setEditando(e)} title="Editar" style={{ padding:"5px 8px", background:"transparent", border:"none", color:C.gris, cursor:"pointer", fontSize:14 }}>✏️</button>
                      <button onClick={()=>eliminar(e.rut, e.nombre)} title="Eliminar" style={{ padding:"5px 8px", background:"transparent", border:"none", color:"#CCC", cursor:"pointer", fontSize:14 }}>✕</button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {editando && (
        <Modal onClose={()=>setEditando(null)} width={520}>
          <h2 style={{ fontSize:20, fontWeight:800, color:C.oscuro, margin:"0 0 4px 0" }}>{editando.rut && empresas.some(e=>e.rut===editando.rut) ? "Editar empresa" : "Agregar empresa"}</h2>
          <p style={{ fontSize:13, color:C.gris, margin:"0 0 22px 0" }}>El RUT es la clave usada para autocompletar en los diagnósticos.</p>
          <div style={{ display:"flex", flexDirection:"column", gap:12 }}>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:12 }}>
              {campo("RUT *","rut","Ej: 76.543.210-K")}
              {campo("Nombre de la empresa *","nombre")}
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr 1fr", gap:12 }}>
              {campo("País","pais")}
              {campoSelect("Región","region",REGIONES_CHILE)}
              {campo("Comuna","comuna")}
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:12 }}>
              {campoSelect("Macrocategoría","rubro",RUBRO_OPCIONES)}
              {campoSelect("Tamaño","tamano",TAMANO_OPCIONES)}
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:12 }}>
              {campo("Representante","representante")}
              {campo("Facturación total","facturacion_total")}
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr", gap:12 }}>
              {campo("Accidentes laborales (últ. año)","accidentes_laborales")}
            </div>
          </div>
          <div style={{ display:"flex", gap:10, marginTop:24 }}>
            <button onClick={()=>setEditando(null)} style={{ flex:1, padding:"11px", border:`1px solid ${C.borde}`, borderRadius:8, background:"transparent", color:C.gris, cursor:"pointer" }}>Cancelar</button>
            <button onClick={guardar} disabled={guardando} style={{ flex:2, padding:"11px", background:guardando?C.grisCl:`linear-gradient(135deg,${C.verde},${C.azul})`, border:"none", borderRadius:8, color:"#fff", fontWeight:700, cursor:guardando?"wait":"pointer" }}>{guardando?"Guardando…":"Guardar"}</button>
          </div>
        </Modal>
      )}
    </div>
  );
}

/* ═══════════════════════════════════════════
   PANTALLA PROYECTOS (HOME)
═══════════════════════════════════════════ */
function PantallaProyectos({ proyectos, onSeleccionar, onCrear, onEditar, onEliminar }) {
  const [showNew, setShowNew] = useState(false);
  const [editando, setEditando] = useState(null); // programa que se está editando
  const [nombre, setNombre] = useState("");
  const [logoUrl, setLogoUrl] = useState("");
  const [descripcion, setDescripcion] = useState("");
  const [color, setColor] = useState("#2B7BBF");
  const [metaProveedores, setMetaProveedores] = useState("100");
  const [passwordExterna, setPasswordExterna] = useState("");

  const abrirEditar = (p) => {
    setEditando(p);
    setNombre(p.nombre);
    setLogoUrl(p.logoUrl||"");
    setDescripcion(p.descripcion||"");
    setColor(p.color||"#2B7BBF");
    setMetaProveedores(p.metaProveedores ? String(p.metaProveedores) : "");
    setPasswordExterna(p.passwordExterna||"");
  };
  const guardarEdicion = () => {
    if (!nombre.trim()) return;
    if (!metaProveedores || Number(metaProveedores)<=0) { window.alert("Ingresa una meta de proveedores válida (mayor a 0)."); return; }
    onEditar({...editando, nombre:nombre.trim(), logoUrl, descripcion, color, metaProveedores:Number(metaProveedores), passwordExterna:passwordExterna.trim()});
    setEditando(null);
  };



  const crear = () => {
    if (!nombre.trim()) return;
    if (!metaProveedores || Number(metaProveedores)<=0) { window.alert("Ingresa una meta de proveedores válida (mayor a 0)."); return; }
    onCrear({ id: Date.now().toString(), nombre: nombre.trim(), logoUrl, descripcion, color, metaProveedores:Number(metaProveedores), passwordExterna:passwordExterna.trim(), diagnosticos: [] });
    setShowNew(false); setNombre(""); setLogoUrl(""); setDescripcion(""); setColor("#2B7BBF"); setMetaProveedores("100"); setPasswordExterna("");
  };

  return (
    <div style={{ flex:1, padding:"36px 40px", overflowY:"auto" }}>
      <div style={{ maxWidth:1000, margin:"0 auto" }}>
        <div style={{ display:"flex", alignItems:"flex-end", justifyContent:"space-between", marginBottom:32, flexWrap:"wrap", gap:12 }}>
          <div>
            <div style={{ fontSize:11, color:C.gris, letterSpacing:2, textTransform:"uppercase", marginBottom:4 }}>Panel principal</div>
            <h1 style={{ fontSize:28, fontWeight:800, color:C.oscuro, margin:0 }}>Programas y Proyectos</h1>
            <p style={{ fontSize:14, color:C.gris, margin:"6px 0 0 0" }}>Cada programa corresponde a una empresa colaboradora con sus proveedores evaluados.</p>
          </div>
          <button onClick={()=>setShowNew(true)} style={{ padding:"11px 22px", background:`linear-gradient(135deg,${C.verde},${C.azul})`, border:"none", borderRadius:10, color:"#fff", fontSize:14, fontWeight:700, cursor:"pointer", whiteSpace:"nowrap" }}>+ Nuevo programa</button>
        </div>

        {proyectos.length === 0 ? (
          <div style={{ background:C.blanco, border:`2px dashed ${C.borde}`, borderRadius:16, padding:64, textAlign:"center" }}>
            <div style={{ fontSize:48, marginBottom:12 }}>🏢</div>
            <div style={{ fontSize:18, fontWeight:700, color:C.oscuro, marginBottom:6 }}>Sin programas creados</div>
            <p style={{ color:C.gris, fontSize:14, marginBottom:24 }}>Crea tu primer programa para comenzar a gestionar diagnósticos de proveedores.</p>
            <button onClick={()=>setShowNew(true)} style={{ padding:"11px 24px", background:`linear-gradient(135deg,${C.verde},${C.azul})`, border:"none", borderRadius:10, color:"#fff", fontSize:14, fontWeight:700, cursor:"pointer" }}>+ Crear primer programa</button>
          </div>
        ) : (
          <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fill,minmax(280px,1fr))", gap:18 }}>
            {proyectos.map(p => {
              const total = (p.diagnosticos||[]).length;
              const con = (p.diagnosticos||[]).filter(d=>d.tipo==="entrada"&&(p.diagnosticos||[]).some(x=>x.tipo==="salida"&&x.empresaId===d.empresaId)).length;
              return (
                <div key={p.id} style={{ background:C.blanco, borderRadius:14, border:`1px solid ${C.borde}`, overflow:"hidden", boxShadow:"0 2px 12px rgba(0,0,0,0.06)", cursor:"pointer", transition:"transform 0.15s,box-shadow 0.15s" }}
                  onMouseEnter={e=>{e.currentTarget.style.transform="translateY(-3px)";e.currentTarget.style.boxShadow="0 8px 28px rgba(0,0,0,0.12)";}}
                  onMouseLeave={e=>{e.currentTarget.style.transform="none";e.currentTarget.style.boxShadow="0 2px 12px rgba(0,0,0,0.06)";}}>
                  {/* Banner color */}
                  <div style={{ height:7, background:`linear-gradient(90deg,${p.color||C.verde},${C.azul})` }}/>
                  <div style={{ padding:"20px 20px 16px 20px" }} onClick={()=>onSeleccionar(p)}>
                    <div style={{ display:"flex", alignItems:"center", gap:14, marginBottom:14 }}>
                      {p.logoUrl ? (
                        <img src={p.logoUrl} alt={p.nombre} style={{ width:52, height:52, objectFit:"contain", borderRadius:8, background:C.fondo, padding:4 }}/>
                      ) : (
                        <div style={{ width:52, height:52, borderRadius:8, background:`${p.color||C.azul}18`, display:"flex", alignItems:"center", justifyContent:"center", fontSize:22, fontWeight:800, color:p.color||C.azul }}>
                          {p.nombre.charAt(0).toUpperCase()}
                        </div>
                      )}
                      <div>
                        <div style={{ fontSize:17, fontWeight:800, color:C.oscuro, lineHeight:1.2 }}>{p.nombre}</div>
                        {p.descripcion && <div style={{ fontSize:12, color:C.gris, marginTop:3 }}>{p.descripcion}</div>}
                      </div>
                    </div>
                    <div style={{ display:"flex", gap:10 }}>
                      <div style={{ flex:1, background:C.fondo, borderRadius:8, padding:"10px 12px", textAlign:"center" }}>
                        <div style={{ fontSize:22, fontWeight:800, color:C.azul }}>{total}</div>
                        <div style={{ fontSize:10, color:C.gris, fontWeight:600 }}>Diagnósticos</div>
                      </div>
                      <div style={{ flex:1, background:C.fondo, borderRadius:8, padding:"10px 12px", textAlign:"center" }}>
                        <div style={{ fontSize:22, fontWeight:800, color:C.verde }}>{(p.diagnosticos||[]).filter(d=>d.tipo==="entrada").length}</div>
                        <div style={{ fontSize:10, color:C.gris, fontWeight:600 }}>Proveedores</div>
                      </div>
                    </div>
                  </div>
                  <div style={{ borderTop:`1px solid ${C.borde}`, display:"flex" }}>
                    <button onClick={()=>onSeleccionar(p)} style={{ flex:1, padding:"10px", border:"none", background:"transparent", color:C.azul, fontWeight:700, fontSize:12, cursor:"pointer" }}>Abrir →</button>
                    <button onClick={e=>{e.stopPropagation();abrirEditar(p);}} style={{ padding:"10px 14px", border:"none", background:"transparent", color:C.gris, fontSize:12, cursor:"pointer" }}>✏️</button>
                    <button onClick={e=>{e.stopPropagation();const pw=window.prompt(`Para eliminar "${p.nombre}" escribe la contraseña:`);if(pw==="Cidere123")onEliminar(p.id);else if(pw!==null)window.alert("Contraseña incorrecta.");}} style={{ padding:"10px 14px", border:"none", background:"transparent", color:"#CCC", fontSize:13, cursor:"pointer" }}>✕</button>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </div>

      {editando && (
        <Modal onClose={()=>setEditando(null)} width={460}>
          <h2 style={{ fontSize:20, fontWeight:800, color:C.oscuro, margin:"0 0 4px 0" }}>Editar programa</h2>
          <p style={{ fontSize:13, color:C.gris, margin:"0 0 24px 0" }}>Modifica los datos del programa <strong>{editando.nombre}</strong>.</p>
          <div style={{ display:"flex", flexDirection:"column", gap:14 }}>
            {[{label:"Nombre *",val:nombre,set:setNombre,ph:"Ej: CMPC, Arauco…"},{label:"Descripción",val:descripcion,set:setDescripcion,ph:"Descripción del programa"}].map(f=>(
              <div key={f.label}>
                <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>{f.label}</label>
                <input value={f.val} onChange={e=>f.set(e.target.value)} placeholder={f.ph}
                  style={{ width:"100%", padding:"10px 14px", background:C.fondo, border:`1px solid ${C.borde}`, borderRadius:8, color:C.oscuro, fontSize:14, outline:"none", boxSizing:"border-box" }} />
              </div>
            ))}
            <div>
              <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>N° de proveedores objetivo (meta) *</label>
              <input type="number" min="1" value={metaProveedores} onChange={e=>setMetaProveedores(e.target.value)} placeholder="Ej: 100"
                style={{ width:"100%", padding:"10px 14px", background:C.fondo, border:`1px solid ${C.borde}`, borderRadius:8, color:C.oscuro, fontSize:14, outline:"none", boxSizing:"border-box" }} />
              <div style={{ fontSize:11, color:C.grisCl, marginTop:4 }}>Meta total de proveedores a diagnosticar durante el programa (usada para calcular la cobertura en el dashboard).</div>
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:12 }}>
              <div>
                <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>Color</label>
                <div style={{ display:"flex", alignItems:"center", gap:10 }}>
                  <input type="color" value={color} onChange={e=>setColor(e.target.value)} style={{ width:44, height:36, border:"none", background:"none", cursor:"pointer", padding:0 }}/>
                  <span style={{ fontSize:12, color:C.gris }}>{color}</span>
                </div>
              </div>
              <div>
                <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>Logo (URL)</label>
                <input value={logoUrl.startsWith("data:") ? "Imagen subida desde tu computador" : logoUrl} readOnly={logoUrl.startsWith("data:")} onChange={e=>setLogoUrl(e.target.value)} placeholder="https://ejemplo.com/logo.png"
                  style={{ width:"100%", padding:"9px 12px", background:C.fondo, border:`1px solid ${C.borde}`, borderRadius:8, color:C.oscuro, fontSize:13, outline:"none", boxSizing:"border-box" }}/>
                <div style={{ display:"flex", alignItems:"center", gap:8, marginTop:8, flexWrap:"wrap" }}>
                  <label style={{ padding:"6px 12px", border:`1px solid ${C.azul}`, borderRadius:7, color:C.azul, fontSize:12, fontWeight:700, cursor:"pointer" }}>
                    📎 Subir archivo del logo
                    <input type="file" accept="image/*" style={{ display:"none" }} onChange={async e=>{ const f=e.target.files?.[0]; e.target.value=""; if(!f) return; try { setLogoUrl(await leerLogoComoDataUrl(f)); } catch(err) { window.alert(err.message); } }}/>
                  </label>
                  {logoUrl && <button type="button" onClick={()=>setLogoUrl("")} style={{ padding:"6px 12px", background:"transparent", border:`1px solid ${C.borde}`, borderRadius:7, color:C.gris, fontSize:12, cursor:"pointer" }}>Quitar logo</button>}
                </div>
                <div style={{ fontSize:11, color:C.grisCl, marginTop:6 }}>Recomendado: sube el archivo. Un enlace externo puede verse en pantalla pero no salir en los PDF.</div>
              </div>
            </div>
            {logoUrl && (
              <div style={{ display:"flex", alignItems:"center", gap:12, background:C.headerBg, borderRadius:8, padding:"10px 14px" }}>
                <img src={CIDERE_LOGO_B64} alt="CIDERE" style={{ height:28, objectFit:"contain" }}/>
                <div style={{ width:1, height:28, background:"rgba(255,255,255,0.2)" }}/>
                <img src={logoUrl} alt="" style={{ height:28, objectFit:"contain", background:"rgba(255,255,255,0.9)", borderRadius:4, padding:"2px 6px" }}/>
              </div>
            )}
            <div style={{ borderTop:`1px solid ${C.borde}`, paddingTop:14 }}>
              <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>🔒 Contraseña de acceso externo (opcional)</label>
              <input value={passwordExterna} onChange={e=>setPasswordExterna(e.target.value)} placeholder="Ej: cmpc2026"
                style={{ width:"100%", padding:"10px 14px", background:C.fondo, border:`1px solid ${C.borde}`, borderRadius:8, color:C.oscuro, fontSize:14, outline:"none", boxSizing:"border-box" }} />
              <div style={{ fontSize:11, color:C.grisCl, marginTop:4 }}>Quien la use podrá ver solo el Dashboard y descargar fichas de este programa — sin editar nada. Déjala vacía para desactivar el acceso externo a este programa.</div>
            </div>
          </div>
          <div style={{ display:"flex", gap:10, marginTop:24 }}>
            <button onClick={()=>setEditando(null)} style={{ flex:1, padding:"11px", border:`1px solid ${C.borde}`, borderRadius:8, background:"transparent", color:C.gris, cursor:"pointer" }}>Cancelar</button>
            <button onClick={guardarEdicion} style={{ flex:2, padding:"11px", background:`linear-gradient(135deg,${C.verde},${C.azul})`, border:"none", borderRadius:8, color:"#fff", fontWeight:700, cursor:"pointer" }}>Guardar cambios</button>
          </div>
        </Modal>
      )}

      {showNew && (
        <Modal onClose={()=>setShowNew(false)} width={460}>
          <h2 style={{ fontSize:20, fontWeight:800, color:C.oscuro, margin:"0 0 4px 0" }}>Nuevo programa</h2>
          <p style={{ fontSize:13, color:C.gris, margin:"0 0 24px 0" }}>Crea un programa para una empresa colaboradora (ej: CMPC, Arauco).</p>
          <div style={{ display:"flex", flexDirection:"column", gap:14 }}>
            {[{label:"Nombre de la empresa colaboradora *",val:nombre,set:setNombre,ph:"Ej: CMPC, Arauco, SQM…"},{label:"Descripción del programa",val:descripcion,set:setDescripcion,ph:"Ej: Programa proveedores locales 2025"}].map(f=>(
              <div key={f.label}>
                <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>{f.label}</label>
                <input value={f.val} onChange={e=>f.set(e.target.value)} placeholder={f.ph}
                  style={{ width:"100%", padding:"10px 14px", background:C.fondo, border:`1px solid ${C.borde}`, borderRadius:8, color:C.oscuro, fontSize:14, outline:"none", boxSizing:"border-box" }} />
              </div>
            ))}
            <div>
              <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>N° de proveedores objetivo (meta) *</label>
              <input type="number" min="1" value={metaProveedores} onChange={e=>setMetaProveedores(e.target.value)} placeholder="Ej: 100"
                style={{ width:"100%", padding:"10px 14px", background:C.fondo, border:`1px solid ${C.borde}`, borderRadius:8, color:C.oscuro, fontSize:14, outline:"none", boxSizing:"border-box" }} />
              <div style={{ fontSize:11, color:C.grisCl, marginTop:4 }}>Meta total de proveedores a diagnosticar durante el programa (usada para calcular la cobertura en el dashboard).</div>
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:12 }}>
              <div>
                <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>Color del programa</label>
                <div style={{ display:"flex", alignItems:"center", gap:10 }}>
                  <input type="color" value={color} onChange={e=>setColor(e.target.value)} style={{ width:44, height:36, border:"none", background:"none", cursor:"pointer", padding:0 }}/>
                  <span style={{ fontSize:12, color:C.gris }}>{color}</span>
                </div>
              </div>
              <div>
                <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>Logo empresa colaboradora (URL)</label>
                <input value={logoUrl.startsWith("data:") ? "Imagen subida desde tu computador" : logoUrl} readOnly={logoUrl.startsWith("data:")} onChange={e=>setLogoUrl(e.target.value)} placeholder="https://ejemplo.com/logo.png"
                  style={{ width:"100%", padding:"9px 12px", background:C.fondo, border:`1px solid ${C.borde}`, borderRadius:8, color:C.oscuro, fontSize:13, outline:"none", boxSizing:"border-box" }}/>
                <div style={{ display:"flex", alignItems:"center", gap:8, marginTop:8, flexWrap:"wrap" }}>
                  <label style={{ padding:"6px 12px", border:`1px solid ${C.azul}`, borderRadius:7, color:C.azul, fontSize:12, fontWeight:700, cursor:"pointer" }}>
                    📎 Subir archivo del logo
                    <input type="file" accept="image/*" style={{ display:"none" }} onChange={async e=>{ const f=e.target.files?.[0]; e.target.value=""; if(!f) return; try { setLogoUrl(await leerLogoComoDataUrl(f)); } catch(err) { window.alert(err.message); } }}/>
                  </label>
                  {logoUrl && <button type="button" onClick={()=>setLogoUrl("")} style={{ padding:"6px 12px", background:"transparent", border:`1px solid ${C.borde}`, borderRadius:7, color:C.gris, fontSize:12, cursor:"pointer" }}>Quitar logo</button>}
                </div>
                <div style={{ fontSize:11, color:C.grisCl, marginTop:6 }}>Recomendado: sube el archivo (PNG, JPG o SVG). Un enlace externo puede verse en pantalla pero no salir en los PDF.</div>
              </div>
            </div>
            {/* Preview logos juntos */}
            {logoUrl && (
              <div style={{ display:"flex", alignItems:"center", gap:16, background:C.headerBg, borderRadius:10, padding:"12px 16px" }}>
                <img src={CIDERE_LOGO_B64} alt="CIDERE" style={{ height:32, objectFit:"contain" }}/>
                <div style={{ width:1, height:32, background:"rgba(255,255,255,0.2)" }}/>
                <img src={logoUrl} alt="Colaborador" style={{ height:32, objectFit:"contain", background:"rgba(255,255,255,0.9)", borderRadius:6, padding:"2px 6px" }}/>
                <span style={{ fontSize:11, color:"rgba(255,255,255,0.5)" }}>Así se verá en el header</span>
              </div>
            )}
            <div style={{ borderTop:`1px solid ${C.borde}`, paddingTop:14 }}>
              <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>🔒 Contraseña de acceso externo (opcional)</label>
              <input value={passwordExterna} onChange={e=>setPasswordExterna(e.target.value)} placeholder="Ej: cmpc2026"
                style={{ width:"100%", padding:"10px 14px", background:C.fondo, border:`1px solid ${C.borde}`, borderRadius:8, color:C.oscuro, fontSize:14, outline:"none", boxSizing:"border-box" }} />
              <div style={{ fontSize:11, color:C.grisCl, marginTop:4 }}>Quien la use podrá ver solo el Dashboard y descargar fichas de este programa — sin editar nada. Puedes dejarla vacía y agregarla después editando el programa.</div>
            </div>
          </div>
          <div style={{ display:"flex", gap:10, marginTop:24 }}>
            <button onClick={()=>setShowNew(false)} style={{ flex:1, padding:"11px", border:`1px solid ${C.borde}`, borderRadius:8, background:"transparent", color:C.gris, cursor:"pointer", fontSize:13 }}>Cancelar</button>
            <button onClick={crear} style={{ flex:2, padding:"11px", background:`linear-gradient(135deg,${C.verde},${C.azul})`, border:"none", borderRadius:8, color:"#fff", fontWeight:700, cursor:"pointer", fontSize:13 }}>Crear programa</button>
          </div>
        </Modal>
      )}
    </div>
  );
}

/* ═══════════════════════════════════════════
   VISTA DE UN PROGRAMA (diagnósticos dentro)
═══════════════════════════════════════════ */
/* ── Coordenadas de regiones de Chile ── */
// TODO: verificar existencia de campos lat/lng por región en Supabase; por ahora se usa esta tabla estática
// como aproximación (coordenadas de la capital regional), ya que el campo "región" es texto libre ingresado
// por el consultor y no está vinculado a una tabla de ubicaciones en la base de datos.
const REGIONES_COORDS = {
  "Arica y Parinacota":[-18.4783,-70.3126],"Tarapacá":[-20.2137,-70.1522],
  "Antofagasta":[-23.6509,-70.3954],"Atacama":[-27.3668,-70.3322],
  "Coquimbo":[-29.9533,-71.3395],"Valparaíso":[-33.0472,-71.6127],
  "Metropolitana":[-33.4569,-70.6483],"O'Higgins":[-34.1703,-70.7444],
  "Maule":[-35.4264,-71.6554],"Ñuble":[-36.7226,-72.1034],
  "Biobío":[-37.0228,-73.0246],"La Araucanía":[-38.9489,-72.3311],
  "Los Ríos":[-39.8142,-73.2459],"Los Lagos":[-41.4717,-72.9369],
  "Aysén":[-45.5752,-72.0662],"Magallanes":[-53.1638,-70.9171],
};

/* ── Normalización de rubros a categorías macro ── */
// TODO: verificar si conviene guardar rubro_categoria en Supabase; por ahora se deriva del texto libre
/* ── Opciones fijas para estandarizar Rubro y Tamaño (evita "Pequeña"/"pequeña"/"MEDIANA") ── */
const RUBRO_OPCIONES = ["Insumos", "MRO", "Proyectos", "Servicios Forestales", "Servicios Indirectos", "Servicios Industriales", "Servicios Logísticos", "Transporte", "Otros"];
const TAMANO_OPCIONES = ["Microempresa", "Pequeña", "Mediana", "Grande"];
const REGIONES_CHILE = ["Arica y Parinacota","Tarapacá","Antofagasta","Atacama","Coquimbo","Valparaíso","Metropolitana","O'Higgins","Maule","Ñuble","Biobío","La Araucanía","Los Ríos","Los Lagos","Aysén","Magallanes"];

/* ── Ante duplicados de un mismo tipo (p.ej. varios "entrada" de una empresa), elige el más
   confiable: no-borrador antes que borrador, más preguntas respondidas, y el más reciente. ── */
function mejorDiagnostico(lista) {
  if (!lista || lista.length === 0) return undefined;
  if (lista.length === 1) return lista[0];
  return [...lista].sort((a,b) => {
    if (!!a._borrador !== !!b._borrador) return a._borrador ? 1 : -1;
    const ra = Object.keys(a.datosEntrada||a.datosSalida||{}).length;
    const rb = Object.keys(b.datosEntrada||b.datosSalida||{}).length;
    if (rb !== ra) return rb - ra;
    const fa = new Date(a.fechaGuardado||a.fechaInicial||0).getTime();
    const fb = new Date(b.fechaGuardado||b.fechaInicial||0).getTime();
    return fb - fa;
  })[0];
}

function normalizarRubro(rubroRaw) {
  const t = (rubroRaw||"").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"").trim();
  if (!t) return "Otros";
  if (RUBRO_OPCIONES.some(o => o.toLowerCase()===t)) return RUBRO_OPCIONES.find(o => o.toLowerCase()===t);
  if (t.includes("transporte")) return "Transporte";
  if (t.includes("forest")||t.includes("silvicultura")) return "Servicios Forestales";
  if (t.includes("logistic")||t.includes("bodegaje")||t.includes("almacen")||t.includes("distribuc")) return "Servicios Logísticos";
  if (t.includes("maestranza")||t.includes("metalmecan")||t.includes("metalic")||t.includes("soldadur")||t.includes("calderer")) return "Servicios Industriales";
  if (t.includes("construc")||t.includes("obra")||t.includes("edifici")||t.includes("arquitect")||t.includes("ingenier")||t.includes("civil")) return "Proyectos";
  if (t.includes("capacitac")||t.includes("otec")||t.includes("consultor")||t.includes("asesor")||t.includes("administrat")||t.includes("legal")||t.includes("contab")) return "Servicios Indirectos";
  if (t.includes("mantenci")||t.includes("mantenimiento")||t.includes("montaje")||t.includes("instalac")||t.includes("aseo")||t.includes("mecanic")||t.includes("electric")) return "MRO";
  if (t.includes("ferreter")||t.includes("arriendo")||t.includes("maquinaria")||t.includes("equipo")||t.includes("repuesto")||t.includes("herramient")||t.includes("neumatic")||t.includes("lubricant")||t.includes("insumo")) return "Insumos";
  return "Otros";
}

/* ════════════════════════════════════════════════════════════════════════════
   INDICADORES DE CIERRE → planilla "Indicadores DPL" (pestaña Datos) / Excel
   Toma un diagnóstico FINAL publicado (+ su inicial) y arma una fila con lo que la app sabe:
   empresa, macrocategoría, comuna, puntaje por dimensión (inicial/final, escala 1-5),
   personas y clientes (indicadores de las dimensiones). Todo lo demás (talleres, notas,
   mentorías, ventas y contratos con CMPC…) queda intacto en la planilla.
   ════════════════════════════════════════════════════════════════════════════ */
const _numIndic = (v) => {
  if (v === null || v === undefined || v === "") return null;
  const n = typeof v === "number" ? v : parseFloat(String(v).replace(/\./g,"").replace(",","."));
  return Number.isFinite(n) ? n : null;
};
const _r1 = (n) => (n === null || n === undefined) ? null : Math.round(n*10)/10;
const _mismaEmpresa = (a, b) => {
  const n = (s) => (s||"").toString().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/[^a-z0-9]/g,"");
  return n(a) !== "" && n(a) === n(b);
};

/* Busca el diagnóstico inicial que corresponde a uno final (mismo id base; si no, mismo RUT o nombre). */
function diagInicialDeCierre(diagnosticos, dFinal) {
  const lista = (diagnosticos||[]).filter(d => d.tipo==="entrada");
  const baseId = (dFinal.id||"").replace(/_final(_new)?$/,"");
  const porId = lista.filter(d => d.id === baseId);
  if (porId.length) return mejorDiagnostico(porId);
  const rut = (dFinal.infoGeneral?.rut||"").replace(/[^0-9kK]/g,"").toLowerCase();
  const porRut = rut ? lista.filter(d => (d.infoGeneral?.rut||"").replace(/[^0-9kK]/g,"").toLowerCase() === rut) : [];
  if (porRut.length) return mejorDiagnostico(porRut);
  return mejorDiagnostico(lista.filter(d => _mismaEmpresa(d.infoGeneral?.empresa, dFinal.infoGeneral?.empresa)));
}

/* Busca el diagnóstico final (publicado) que corresponde a un inicial. */
function diagFinalDeInicial(diagnosticos, dInicial) {
  const lista = (diagnosticos||[]).filter(d => d.tipo==="salida" && !d._borrador);
  const porId = lista.filter(d => d.id === dInicial.id + "_final");
  if (porId.length) return mejorDiagnostico(porId);
  const rut = (dInicial.infoGeneral?.rut||"").replace(/[^0-9kK]/g,"").toLowerCase();
  const porRut = rut ? lista.filter(d => (d.infoGeneral?.rut||"").replace(/[^0-9kK]/g,"").toLowerCase() === rut) : [];
  if (porRut.length) return mejorDiagnostico(porRut);
  return mejorDiagnostico(lista.filter(d => _mismaEmpresa(d.infoGeneral?.empresa, dInicial.infoGeneral?.empresa)));
}

function filaIndicadoresCierre(dims, dInicial, dFinal) {
  const info = dInicial?.infoGeneral || dFinal?.infoGeneral || {};
  const infoF = dFinal?.infoGeneral || {};
  const srcI = dInicial?.datosEntrada || {};
  const srcF = dFinal ? (Object.keys(dFinal.datosSalida||{}).length>0 ? dFinal.datosSalida : (dFinal.datosEntrada||{})) : {};
  const indI = dInicial?.indicadoresEntrada || {};
  const indF = dFinal ? (Object.keys(dFinal.indicadoresSalida||{}).length>0 ? dFinal.indicadoresSalida : (dFinal.indicadoresEntrada||{})) : {};

  const puntajeInicial = {}, puntajeFinal = {};
  (dims||[]).forEach(d => {
    const vi = dInicial ? _r1(pdim(d, srcI)) : null;
    const vf = dFinal   ? _r1(pdim(d, srcF)) : null;
    if (vi !== null) puntajeInicial[d.nombre] = vi;
    if (vf !== null) puntajeFinal[d.nombre] = vf;
  });

  const dimDe = (re) => (dims||[]).find(d => re.test(d.indicadorObjetivo?.label||""));
  const dPers = dimDe(/personas|dotaci/i);
  const dCli  = dimDe(/clientes/i);
  const out = {
    empresa: (info.empresa || infoF.empresa || "").trim(),
    macrocategoria: normalizarRubro(info.rubro || infoF.rubro),
    comuna: (info.comuna || infoF.comuna || "").trim(),
    puntajeInicial, puntajeFinal,
    personasInicial: dPers ? _numIndic(indI[dPers.id]) : null,
    personasFinal:   dPers ? _numIndic(indF[dPers.id]) : null,
    clientesInicial: dCli  ? _numIndic(indI[dCli.id])  : null,
    clientesFinal:   dCli  ? _numIndic(indF[dCli.id])  : null,
  };
  Object.keys(out).forEach(k => { if (out[k] === null || out[k] === "") delete out[k]; });
  return out;
}

/* Envía una acción cualquiera (p. ej. "borrar") al Apps Script. Devuelve {ok, detalle}. */
async function enviarAccionAPlanilla(url, payload) {
  const body = JSON.stringify(payload);
  try {
    const resp = await fetch(url, { method:"POST", headers:{ "Content-Type":"text/plain;charset=utf-8" }, body, redirect:"follow" });
    const j = await resp.json().catch(()=>null);
    if (j && j.ok) return { ok:true, detalle:j.resultado };
    return { ok:false, detalle: j?.error || ("Respuesta inesperada (" + resp.status + ")") };
  } catch (e) {
    return { ok:false, detalle:"no se pudo leer la respuesta de Google" };
  }
}

/* Envía una fila a la planilla (Apps Script). Devuelve {ok, confirmado, detalle}. */
async function enviarFilaAPlanilla(url, programaNombre, fila) {
  const body = JSON.stringify({ accion:"upsert", programa: programaNombre, ...fila });
  try {
    const resp = await fetch(url, { method:"POST", headers:{ "Content-Type":"text/plain;charset=utf-8" }, body, redirect:"follow" });
    const j = await resp.json().catch(()=>null);
    if (j && j.ok) return { ok:true, confirmado:true, detalle:j.resultado };
    return { ok:false, detalle: j?.error || ("Respuesta inesperada (" + resp.status + ")") };
  } catch (e) {
    // Algunos navegadores no dejan leer la respuesta; reintenta "a ciegas" (el dato igual llega).
    try {
      await fetch(url, { method:"POST", mode:"no-cors", headers:{ "Content-Type":"text/plain;charset=utf-8" }, body });
      return { ok:true, confirmado:false };
    } catch (e2) { return { ok:false, detalle: e2.message || "Sin conexión" }; }
  }
}

/* Todas las filas de cierre de un programa: una por empresa con diagnóstico final publicado. */
function filasCierreDePrograma(programa, dims, { soloConFinal=true } = {}) {
  const diags = (programa?.diagnosticos||[]).filter(d => !d._borrador);
  const finales = diags.filter(d => d.tipo==="salida");
  const vistos = new Set();
  const filas = [];
  finales.forEach(f => {
    const ini = diagInicialDeCierre(diags, f);
    const fila = filaIndicadoresCierre(dims, ini, f);
    const clave = fila.empresa.toLowerCase();
    if (!fila.empresa || vistos.has(clave)) return;
    vistos.add(clave); filas.push(fila);
  });
  if (!soloConFinal) {
    diags.filter(d => d.tipo==="entrada").forEach(i => {
      const fila = filaIndicadoresCierre(dims, i, null);
      const clave = fila.empresa.toLowerCase();
      if (!fila.empresa || vistos.has(clave)) return;
      vistos.add(clave); filas.push(fila);
    });
  }
  return filas;
}

/* Excel con el MISMO orden de columnas de la pestaña "Datos" de Indicadores DPL, listo para pegar. */
const _NOMBRES_DIM_PLANILLA = ["Digitalización","Operatividad y Calidad","Personas y Cultura","Financiera y Adminitración","Sostenibilidad","Estratégica y Comercial"];
async function descargarExcelIndicadores(programa, dims, opciones) {
  await cargarLibExcel();
  const filas = filasCierreDePrograma(programa, dims, opciones);
  const clave6 = (s) => (s||"").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/[^a-z]/g,"").slice(0,6);
  const valDim = (mapa, nombrePlanilla) => {
    const k = clave6(nombrePlanilla);
    const hit = Object.keys(mapa||{}).find(n => clave6(n) === k);
    return hit !== undefined ? mapa[hit] : "";
  };
  const grupos = ["","",""].concat(Array(10).fill("Asistencia"), [""], Array(10).fill("Nota"), [""],
    Array(6).fill("Puntaje Inicial Dimensión"), Array(6).fill("Puntaje Final Dimensión"), ["primeros 6 meses","últimos 6 meses"], Array(13).fill(""), []);
  const enc = ["Empresa","Macrocategoria","Comuna"]
    .concat(Array.from({length:10},(_,i)=>"Taller "+(i+1)), ["Mentorias realizadas"])
    .concat(Array.from({length:10},(_,i)=>"Test "+(i+1)), ["Aprobo"])
    .concat(_NOMBRES_DIM_PLANILLA, _NOMBRES_DIM_PLANILLA)
    .concat(["Ventas totales inicial","Ventas totales final","Ventas a CMPC inicial","Ventas a CMPC final",
      "Cantidad de personas contratadas inicial","Cantidad de personas contratadas final","Contratos con CMPC inicial","Contratos con CMPC final",
      "Implementó mejoras","Vende a CMPC incial","Vende a CMPC final","Proporción de ventas a CMPC inicial","Proporción de ventas a CMPC final",
      "Número de clientes actual","Número de clientes finales","Cantidad de veces que ha participado en el programa"]);
  const filasXls = filas.map(f => {
    const r = Array(enc.length).fill("");
    const set = (nombre, v, desde=0) => { const i = enc.indexOf(nombre, desde); if (i>=0 && v!==undefined && v!==null) r[i] = v; };
    set("Empresa", f.empresa); set("Macrocategoria", f.macrocategoria); set("Comuna", f.comuna);
    _NOMBRES_DIM_PLANILLA.forEach((n, i) => { r[25+i] = valDim(f.puntajeInicial, n); r[31+i] = valDim(f.puntajeFinal, n); });
    set("Cantidad de personas contratadas inicial", f.personasInicial); set("Cantidad de personas contratadas final", f.personasFinal);
    set("Número de clientes actual", f.clientesInicial); set("Número de clientes finales", f.clientesFinal);
    return r;
  });
  const wb = window.XLSX.utils.book_new();
  const ws = window.XLSX.utils.aoa_to_sheet([grupos.slice(0, enc.length).concat(Array(Math.max(0, enc.length-grupos.length)).fill("")), enc, ...filasXls]);
  ws["!cols"] = enc.map((h,i) => ({ wch: i===0 ? 42 : (i<3 ? 20 : 14) }));
  window.XLSX.utils.book_append_sheet(wb, ws, "Datos");
  const nombre = "Indicadores_cierre_" + (programa?.nombre||"programa").replace(/[^A-Za-z0-9]+/g,"_") + "_" + new Date().toISOString().slice(0,10) + ".xlsx";
  window.XLSX.writeFile(wb, nombre);
  return filas.length;
}

function MapaLeaflet({ regiones, getNivel, a5to100 }) {
  const mapRef = useRef(null);
  const mapInstanceRef = useRef(null);

  useEffect(() => {
    // Cargar CSS de Leaflet
    if (!document.getElementById("leaflet-css")) {
      const link = document.createElement("link");
      link.id = "leaflet-css";
      link.rel = "stylesheet";
      link.href = "https://unpkg.com/leaflet@1.9.4/dist/leaflet.css";
      document.head.appendChild(link);
    }
    // Cargar JS de Leaflet
    const initMap = () => {
      if (!mapRef.current || mapInstanceRef.current) return;
      const L = window.L;
      if (!L) return;
      const map = L.map(mapRef.current, { center:[-37,-71], zoom:5, zoomControl:true });
      mapInstanceRef.current = map;
      L.tileLayer("https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png", {
        attribution:"© OpenStreetMap contributors", maxZoom:18
      }).addTo(map);
      const maxCount = Math.max(...regiones.map(r=>r.count), 1);
      regiones.forEach(r => {
        const coords = REGIONES_COORDS[r.nombre];
        if (!coords) return;
        const n = getNivel(r.prom);
        const pct = a5to100(r.prom);
        const radius = 10 + Math.round((r.count/maxCount)*30);
        const circle = L.circleMarker(coords, {
          radius, color:"#fff", weight:2,
          fillColor: n.color, fillOpacity:0.85
        }).addTo(map);
        circle.bindPopup(`
          <div style="font-family:Segoe UI,Arial,sans-serif;min-width:160px;">
            <div style="font-size:13px;font-weight:800;color:#1C2B3A;margin-bottom:2px;">${r.nombre}</div>
            <div style="font-size:10px;color:#8A9BB0;margin-bottom:6px;">${r.pais||"Chile"}</div>
            <div style="font-size:11px;color:#5A7A9A;margin-bottom:2px;">Proveedores: <strong>${r.count}</strong></div>
            <div style="font-size:11px;color:#5A7A9A;margin-bottom:2px;">Puntaje promedio: <strong style="color:${n.color}">${fmtPunt(r.prom,2)} · ${n.label}</strong></div>
            <div style="font-size:11px;color:#5A7A9A;">Rubro predominante: <strong>${r.rubroPred}</strong></div>
          </div>`);
      });
      // Ajustar vista a los marcadores
      const validCoords = regiones.filter(r=>REGIONES_COORDS[r.nombre]).map(r=>REGIONES_COORDS[r.nombre]);
      if (validCoords.length > 1) map.fitBounds(validCoords, { padding:[20,20] });
    };
    if (window.L) {
      initMap();
    } else {
      const script = document.createElement("script");
      script.src = "https://unpkg.com/leaflet@1.9.4/dist/leaflet.js";
      script.onload = initMap;
      document.head.appendChild(script);
    }
    return () => {
      if (mapInstanceRef.current) {
        mapInstanceRef.current.remove();
        mapInstanceRef.current = null;
      }
    };
  }, [regiones.length]);

  return (
    <div>
      <div ref={mapRef} id="mapa-leaflet-live" style={{ height:320, borderRadius:10, overflow:"hidden", border:"1px solid #DDE6EF" }}/>
      <div style={{ display:"flex", gap:12, marginTop:10, flexWrap:"wrap" }}>
        {["Bajo (0-40%)", "Medio (41-70%)", "Alto (71-100%)"].map((l,i) => {
          const colors = ["#E74C3C","#D4AC0D","#3BAD8A"];
          return <div key={i} style={{ display:"flex", alignItems:"center", gap:5 }}>
            <div style={{ width:12, height:12, borderRadius:"50%", background:colors[i], border:"1.5px solid #fff", boxShadow:"0 1px 3px rgba(0,0,0,0.2)" }}/>
            <span style={{ fontSize:10, color:"#637D92" }}>{l}</span>
          </div>;
        })}
        <div style={{ display:"flex", alignItems:"center", gap:5 }}>
          <div style={{ display:"flex", gap:3, alignItems:"center" }}>
            <div style={{ width:8, height:8, borderRadius:"50%", background:"#8A9BB0" }}/>
            <div style={{ width:14, height:14, borderRadius:"50%", background:"#8A9BB0" }}/>
            <div style={{ width:20, height:20, borderRadius:"50%", background:"#8A9BB0" }}/>
          </div>
          <span style={{ fontSize:10, color:"#637D92" }}>= N° de proveedores</span>
        </div>
      </div>
    </div>
  );
}

/* ═══════════════════════════════════════════
   ACTUALIZACIÓN MASIVA — vincula diagnósticos existentes con la Base de Empresas
═══════════════════════════════════════════ */
const normalizarNombreEmpresa = (s) => (s||"")
  .toString().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"")
  .replace(/\b(spa|ltda|limitada|s\.?a\.?|eirl|e\.i\.r\.l\.?|cia|compania|compañia|y cia|hnos|hermanos)\b/g,"")
  .replace(/[^a-z0-9]/g,"").trim();

function PanelActualizacionMasiva({ programa, dims, onAplicar, onClose }) {
  const [cargando, setCargando] = useState(true);
  const [propuestas, setPropuestas] = useState([]);
  const [aplicando, setAplicando] = useState(false);

  useEffect(() => {
    (async () => {
      const empresas = await sbGetEmpresas(programa.configId||programa.id);
      const props = [];
      (programa.diagnosticos||[]).forEach(d => {
        if (d.infoGeneral?.rut?.trim()) return; // ya vinculado, no hace falta
        const nombreActual = d.infoGeneral?.empresa || "";
        if (!nombreActual.trim()) return;
        const norm = normalizarNombreEmpresa(nombreActual);
        if (!norm) return;
        let match = empresas.find(e => normalizarNombreEmpresa(e.nombre) === norm);
        let confianza = match ? "alta" : null;
        if (!match) {
          match = empresas.find(e => {
            const en = normalizarNombreEmpresa(e.nombre);
            return en.length>3 && (en.includes(norm) || norm.includes(en));
          });
          confianza = match ? "media" : null;
        }
        if (!match) return;
        props.push({
          diagId: d.id,
          tipo: d.tipo==="entrada" ? "Inicial" : "Final",
          nombreActual,
          match,
          confianza,
          seleccionado: confianza==="alta",
        });
      });
      setPropuestas(props);
      setCargando(false);
    })();
  }, [programa]);

  const toggle = (diagId) => setPropuestas(p => p.map(x => x.diagId===diagId ? {...x, seleccionado:!x.seleccionado} : x));
  const seleccionadas = propuestas.filter(p => p.seleccionado);

  const aplicar = () => {
    setAplicando(true);
    const dimSost = dims.find(d => d.nombre.toLowerCase().includes("sostenibilidad"));
    const actualizaciones = seleccionadas.map(p => {
      const emp = p.match;
      const infoGeneral = {
        rut: emp.rut,
        empresa: emp.nombre || p.nombreActual,
        comuna: emp.comuna || undefined,
        region: REGIONES_CHILE.find(o=>o.toLowerCase()===String(emp.region||"").toLowerCase()) || undefined,
        pais: emp.pais || undefined,
        rubro: RUBRO_OPCIONES.find(o=>o.toLowerCase()===String(emp.rubro||"").toLowerCase()) || undefined,
        tamano: TAMANO_OPCIONES.find(o=>o.toLowerCase()===String(emp.tamano||"").toLowerCase()) || undefined,
        respondente: emp.representante || undefined,
        facturacionTotal: emp.facturacion_total || undefined,
      };
      Object.keys(infoGeneral).forEach(k => infoGeneral[k]===undefined && delete infoGeneral[k]);
      const out = { diagId: p.diagId, infoGeneral };
      if (emp.accidentes_laborales && dimSost) out.indicadoresEntrada = { [dimSost.id]: emp.accidentes_laborales };
      return out;
    });
    onAplicar(actualizaciones);
    setAplicando(false);
    onClose();
  };

  return (
    <Modal onClose={onClose} width={720}>
      <h2 style={{ fontSize:20, fontWeight:800, color:C.oscuro, margin:"0 0 4px 0" }}>🔄 Actualizar empresas desde la Base</h2>
      <p style={{ fontSize:13, color:C.gris, margin:"0 0 20px 0" }}>Busca coincidencias por nombre entre tus diagnósticos (que aún no tienen RUT) y la Base de Empresas. Revisa y elige cuáles aplicar — nada se actualiza sin tu confirmación.</p>

      {cargando ? (
        <div style={{ textAlign:"center", padding:40, color:C.gris }}>Buscando coincidencias…</div>
      ) : propuestas.length === 0 ? (
        <div style={{ textAlign:"center", padding:40, color:C.gris, fontSize:13 }}>No se encontraron coincidencias nuevas. Todos los diagnósticos ya tienen RUT, o ninguno coincide con la Base de Empresas.</div>
      ) : (
        <>
          <div style={{ maxHeight:360, overflowY:"auto", border:`1px solid ${C.borde}`, borderRadius:10 }}>
            {propuestas.map(p => (
              <label key={p.diagId} style={{ display:"flex", alignItems:"flex-start", gap:10, padding:"12px 14px", borderBottom:`1px solid ${C.borde}`, cursor:"pointer", background:p.seleccionado?`${C.verde}08`:"transparent" }}>
                <input type="checkbox" checked={p.seleccionado} onChange={()=>toggle(p.diagId)} style={{ marginTop:3 }}/>
                <div style={{ flex:1 }}>
                  <div style={{ fontSize:13, fontWeight:700, color:C.oscuro }}>{p.nombreActual} <span style={{ fontWeight:400, color:C.grisCl, fontSize:11 }}>({p.tipo})</span></div>
                  <div style={{ fontSize:12, color:C.gris, marginTop:2 }}>
                    → <strong>{p.match.nombre}</strong> — RUT {p.match.rut}
                    <span style={{ marginLeft:8, fontSize:10, fontWeight:700, padding:"2px 7px", borderRadius:4, background:p.confianza==="alta"?"#EAF7F2":"#FFF8EC", color:p.confianza==="alta"?"#16A085":"#A07820" }}>
                      {p.confianza==="alta" ? "✓ coincidencia exacta" : "⚠ posible coincidencia — revisa"}
                    </span>
                  </div>
                </div>
              </label>
            ))}
          </div>
          <div style={{ display:"flex", gap:10, marginTop:20 }}>
            <button onClick={onClose} style={{ flex:1, padding:"11px", border:`1px solid ${C.borde}`, borderRadius:8, background:"transparent", color:C.gris, cursor:"pointer" }}>Cancelar</button>
            <button onClick={aplicar} disabled={seleccionadas.length===0||aplicando} style={{ flex:2, padding:"11px", background:seleccionadas.length===0?C.grisCl:`linear-gradient(135deg,${C.verde},${C.azul})`, border:"none", borderRadius:8, color:"#fff", fontWeight:700, cursor:seleccionadas.length===0?"not-allowed":"pointer" }}>
              {aplicando ? "Aplicando…" : `Aplicar ${seleccionadas.length} seleccionada${seleccionadas.length!==1?"s":""}`}
            </button>
          </div>
        </>
      )}
    </Modal>
  );
}

/* ── Panel "Indicadores de cierre": conectar la planilla, descargar Excel y reenviar todos los cierres ── */
function PanelIndicadoresCierre({ programa, dims, onGuardarWebhook, onClose }) {
  const [url, setUrl] = useState(programa.webhookIndicadores || "");
  const [estado, setEstado] = useState(null); // {c, msg}
  const [ocupado, setOcupado] = useState(false);
  const [verPasos, setVerPasos] = useState(!programa.webhookIndicadores);
  const filas = useMemo(() => filasCierreDePrograma(programa, dims, { soloConFinal:false }), [programa, dims]);
  const urlValida = /^https:\/\/script\.google\.com\/(?:a\/macros\/[^/\s]+|macros)\/s\/[^/\s]+\/exec$/.test(url.trim());
  const guardada = (programa.webhookIndicadores || "") === url.trim() && url.trim() !== "";

  const guardarUrl = () => { onGuardarWebhook(url.trim()); setEstado({ c:C.verde, msg: url.trim() ? "✓ Planilla conectada. Desde ahora cada diagnóstico final publicado se envía solo." : "Conexión eliminada." }); };

  const probar = async () => {
    setOcupado(true); setEstado(null);
    try {
      const r = await fetch(url.trim(), { method:"GET", redirect:"follow" });
      const j = await r.json();
      setEstado(j?.ok ? { c:C.verde, msg:"✓ El receptor responde correctamente." } : { c:"#E74C3C", msg:"La URL responde, pero no parece ser el script correcto." });
    } catch (e) { setEstado({ c:"#E8A020", msg:"No pude leer la respuesta desde el navegador (puede ser normal). Prueba con 'Enviar todos' y revisa tu planilla." }); }
    setOcupado(false);
  };

  const enviarTodos = async () => {
    if (!guardada) { setEstado({ c:"#E8A020", msg:"Primero guarda la URL de la planilla." }); return; }
    if (!window.confirm(`Se enviarán ${filas.length} empresa(s) a la planilla. Las que ya existan se actualizan; las nuevas se agregan al final. ¿Continuar?`)) return;
    setOcupado(true); setEstado({ c:C.azul, msg:`Enviando 0 de ${filas.length}…` });
    let ok = 0, sinConfirmar = 0, fallos = [];
    for (let i = 0; i < filas.length; i++) {
      const r = await enviarFilaAPlanilla(url.trim(), programa.nombre, filas[i]);
      if (r.ok && r.confirmado) ok++; else if (r.ok) sinConfirmar++; else fallos.push(`${filas[i].empresa}: ${r.detalle}`);
      setEstado({ c:C.azul, msg:`Enviando ${i+1} de ${filas.length}…` });
    }
    setOcupado(false);
    setEstado(fallos.length ? { c:"#E74C3C", msg:`${ok} confirmadas, ${fallos.length} con error. ${fallos[0]}` }
      : sinConfirmar > 0 ? { c:"#E8A020", msg:`${sinConfirmar} empresa(s) enviadas SIN confirmación de Google${ok?` (y ${ok} confirmadas)`:""}. Revisa la pestaña Datos: si no aparecen, la implementación del script no está abierta a "Cualquier persona".` }
      : { c:C.verde, msg:`✓ ${ok} empresa(s) confirmadas por la planilla. Revisa la pestaña Datos.` });
  };

  const descargar = async () => {
    setOcupado(true);
    try { const n = await descargarExcelIndicadores(programa, dims, { soloConFinal:false }); setEstado({ c:C.verde, msg:`✓ Excel descargado con ${n} empresa(s).` }); }
    catch (e) { setEstado({ c:"#E74C3C", msg:"No se pudo generar el Excel: " + (e.message||e) }); }
    setOcupado(false);
  };

  const btn = (bg, dis) => ({ padding:"11px 16px", background: dis ? "#C9D3DC" : bg, border:"none", borderRadius:9, color:"#fff", fontSize:13, fontWeight:700, cursor: dis ? "not-allowed" : "pointer", textAlign:"left" });
  return (
    <Modal onClose={onClose} width={640}>
      <div style={{ fontSize:11, color:C.gris, textTransform:"uppercase", letterSpacing:1 }}>Informe de cierre · {programa.nombre}</div>
      <h2 style={{ fontSize:20, fontWeight:800, color:C.oscuro, margin:"2px 0 6px 0" }}>📊 Indicadores de cierre</h2>
      <p style={{ fontSize:13, color:C.gris, margin:"0 0 14px 0", lineHeight:1.5 }}>
        Cada vez que se publica o edita un <b>diagnóstico</b> (inicial o final), la app completa la fila de esa empresa en tu planilla: macrocategoría, comuna, puntaje inicial y final por dimensión, personas y clientes.
        Las demás columnas (talleres, notas, mentorías, ventas y contratos con CMPC) no se tocan.
      </p>

      <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>URL de la planilla (Apps Script)</label>
      <div style={{ display:"flex", gap:8 }}>
        <input value={url} onChange={e=>{setUrl(e.target.value);setEstado(null);}} placeholder="https://script.google.com/macros/s/…/exec"
          style={{ flex:1, padding:"10px 12px", background:C.fondo, border:`1px solid ${url && !urlValida ? "#E74C3C" : C.borde}`, borderRadius:8, color:C.oscuro, fontSize:12.5, outline:"none", boxSizing:"border-box" }}/>
        <button onClick={guardarUrl} disabled={url.trim()!=="" && !urlValida} style={btn(C.verde, url.trim()!=="" && !urlValida)}>Guardar</button>
      </div>
      <div style={{ fontSize:11.5, marginTop:5, color: guardada ? C.verde : C.grisCl }}>
        {guardada ? "● Conectada" : "○ Sin conectar"}
        {guardada && <> · <span onClick={probar} style={{ textDecoration:"underline", cursor:"pointer", color:C.azul }}>probar conexión</span></>}
        {url.trim() && !urlValida && <span style={{ color:"#E74C3C" }}> · Pega la URL completa de la aplicación web (empieza con https://script.google.com/ y termina en /exec)</span>}
      </div>

      <div style={{ display:"flex", flexDirection:"column", gap:10, marginTop:16 }}>
        <button onClick={enviarTodos} disabled={ocupado || !guardada || filas.length===0} style={btn(`linear-gradient(135deg,${C.verde},${C.azul})`, ocupado || !guardada || filas.length===0)}>
          ↑ Enviar todas las empresas a la planilla
          <div style={{ fontSize:11, fontWeight:400, opacity:0.85, marginTop:2 }}>{filas.length} empresa(s) con diagnóstico publicado · útil para cargar de una vez los que ya estaban hechos</div>
        </button>
        <button onClick={descargar} disabled={ocupado || filas.length===0} style={btn("linear-gradient(135deg,#2B7BBF,#1A5A9A)", ocupado || filas.length===0)}>
          ⬇ Descargar Excel (mismo formato de la pestaña Datos)
          <div style={{ fontSize:11, fontWeight:400, opacity:0.85, marginTop:2 }}>Respaldo o para pegar a mano en la planilla</div>
        </button>
      </div>
      {estado && <div style={{ marginTop:12, padding:"10px 14px", background:`${estado.c}15`, border:`1px solid ${estado.c}55`, borderRadius:8, color:estado.c, fontSize:12.5, fontWeight:600 }}>{estado.msg}</div>}

      <div style={{ marginTop:16, borderTop:`1px solid ${C.borde}`, paddingTop:12 }}>
        <div onClick={()=>setVerPasos(v=>!v)} style={{ fontSize:12.5, fontWeight:700, color:C.azul, cursor:"pointer" }}>{verPasos ? "▾" : "▸"} Cómo conectar la planilla (una sola vez)</div>
        {verPasos && (
          <ol style={{ fontSize:12.5, color:C.oscuro, lineHeight:1.65, margin:"8px 0 0 0", paddingLeft:20 }}>
            <li>Abre tu planilla <b>Indicadores DPL</b> en Google Sheets.</li>
            <li>Menú <b>Extensiones → Apps Script</b>. Borra lo que aparezca y pega el contenido del archivo <b>Apps_Script_Indicadores_DPL.gs</b>. Guarda.</li>
            <li>Arriba a la derecha: <b>Implementar → Nueva implementación</b>. Tipo: <b>Aplicación web</b>. Ejecutar como: <b>Yo</b>. Quién tiene acceso: <b>Cualquier persona</b>. Implementar y aceptar los permisos.</li>
            <li>Copia la <b>URL de la aplicación web</b> (termina en /exec), pégala arriba y presiona <b>Guardar</b>.</li>
            <li>Presiona <b>Enviar todas las empresas</b> para cargar las que ya están publicadas.</li>
          </ol>
        )}
      </div>
      <button onClick={onClose} style={{ marginTop:16, width:"100%", padding:"10px", border:`1px solid ${C.borde}`, borderRadius:8, background:"transparent", color:C.gris, cursor:"pointer", fontSize:13 }}>Cerrar</button>
    </Modal>
  );
}

function VistaPrograma({ programa, dims, onNuevoDiag, onAbrirDiag, onEliminarDiag, onVolver, esAdmin, esExterno, onDimsGuardados, onActualizarMasivo, onGuardarWebhook }) {
  const [filtro, setFiltro] = useState("");
  const [ordenDiag, setOrdenDiag] = useState("reciente"); // reciente | antiguo | az | za | puntajeDesc | puntajeAsc | estado
  const [vistaTab, setVistaTab] = useState("dashboard");
  const [filtroEmpresa, setFiltroEmpresa] = useState("todas");
  const [tooltip, setTooltip] = useState(null); // {x,y,text}
  const [seleccionFichas, setSeleccionFichas] = useState(() => new Set());
  const [menuDescargaAbierto, setMenuDescargaAbierto] = useState(null); // nombre de empresa con el menú de descarga abierto
  const [menuDescargaMasivaAbierto, setMenuDescargaMasivaAbierto] = useState(false);
  const [duplicadosAbiertos, setDuplicadosAbiertos] = useState(() => new Set());
  const [descargando, setDescargando] = useState(false);
  const [showEditorContenido, setShowEditorContenido] = useState(false);
  const [showActualizacionMasiva, setShowActualizacionMasiva] = useState(false);
  const [showIndicadores, setShowIndicadores] = useState(false);
  const [toastPrograma, setToastPrograma] = useState(null);
  const showTPrograma = (msg,c=C.verde) => { setToastPrograma({msg,c}); setTimeout(()=>setToastPrograma(null),3000); };
  const pColor = programa.color || C.azul;
  const diags = (programa.diagnosticos||[]).filter(d=>!filtro||(d.infoGeneral?.empresa||"").toLowerCase().includes(filtro.toLowerCase()));

  /* Descarga individual o múltiple (.zip si hay más de una) de Fichas Mentoría */
  const descargarFichasSeleccionadas = async (seleccionados, tipo) => {
    // seleccionados: [{ dInicial, dFinal, nombre }]
    const validos = seleccionados.filter(s => {
      if (tipo==="mentoria"||tipo==="inicial") return !!s.dInicial;
      if (tipo==="final") return !!s.dFinal;
      if (tipo==="comparativo") return !!s.dInicial && !!s.dFinal;
      return false;
    });
    if (validos.length === 0) { window.alert("Ninguna de las empresas seleccionadas tiene ese tipo de ficha disponible."); return; }
    const omitidos = seleccionados.length - validos.length;
    setDescargando(true);
    try {
      await cargarLibsDescarga();
      const construirHTML = (s) => {
        const le = s.dInicial?.infoGeneral?.logoEmpresa || s.dFinal?.infoGeneral?.logoEmpresa || "";
        const prog = { ...(programa||{}), logoUrl: programa?.logoUrl||"" };
        if (tipo === "mentoria") return buildFichaMentorHTML(dims, {...s.dInicial.infoGeneral,logoEmpresa:le}, s.dInicial.datosEntrada||{}, s.dInicial.indicadoresEntrada||{}, prog, null, null, null, null);
        if (tipo === "inicial") return buildFichaIndividualHTML(dims, {...s.dInicial.infoGeneral,logoEmpresa:le}, s.dInicial.datosEntrada||{}, s.dInicial.indicadoresEntrada||{}, prog, false);
        if (tipo === "final") {
          const datosF = Object.keys(s.dFinal.datosSalida||{}).length>0 ? s.dFinal.datosSalida : (s.dFinal.datosEntrada||{});
          const indsF  = Object.keys(s.dFinal.indicadoresSalida||{}).length>0 ? s.dFinal.indicadoresSalida : (s.dFinal.indicadoresEntrada||{});
          return buildFichaIndividualHTML(dims, {...s.dFinal.infoGeneral,logoEmpresa:le}, datosF, indsF, prog, true);
        }
        if (tipo === "comparativo") return buildComparativoHTML(dims, {...s.dInicial.infoGeneral,logoEmpresa:le}, s.dInicial.datosEntrada||{}, s.dFinal.datosSalida||s.dFinal.datosEntrada||{}, s.dInicial.indicadoresEntrada||{}, s.dFinal.indicadoresSalida||s.dFinal.indicadoresEntrada||{}, prog);
      };
      if (validos.length === 1) {
        const s = validos[0];
        const html = construirHTML(s);
        const diagId = (tipo==="final"?s.dFinal:s.dInicial)?.id;
        await descargarFichaPDF(html, { tipo, empresa: s.nombre||"Sin_nombre", programaId: programa.id, programaNombre: programa.nombre, diagId });
      } else {
        const zip = new JSZip();
        const nombresUsados = {};
        for (const s of validos) {
          const html = construirHTML(s);
          const blob = await htmlToPdfBlob(html);
          let filename = nombreArchivoFicha(tipo, s.nombre||"Sin_nombre");
          if (nombresUsados[filename]) { nombresUsados[filename]++; filename = filename.replace(".pdf", `_${nombresUsados[filename]}.pdf`); }
          else nombresUsados[filename] = 1;
          zip.file(filename, blob);
          const diagId = (tipo==="final"?s.dFinal:s.dInicial)?.id;
          registrarDescarga({ tipo, empresa: s.nombre||"Sin_nombre", programaId: programa.id, programaNombre: programa.nombre, diagId, filename });
        }
        const zipBlob = await zip.generateAsync({ type:"blob" });
        const etiquetaTipo = {mentoria:"Mentoria",inicial:"Diagnostico_Inicial",final:"Diagnostico_Final",comparativo:"Comparativo"}[tipo];
        descargarBlob(zipBlob, `Fichas_${etiquetaTipo}_${sanitizarNombreArchivo(programa.nombre)}_${formatearFechaArchivo()}.zip`);
      }
      if (omitidos > 0) window.alert(`${omitidos} empresa(s) se omitieron porque no tenían ese tipo de ficha disponible.`);
      setSeleccionFichas(new Set());
    } catch(err) {
      alert("Error al generar las fichas: " + err.message);
    } finally {
      setDescargando(false);
    }
  };

  /* Descarga cualquiera de los 4 tipos de ficha para una empresa: mentoría, inicial, final o comparativo */
  const descargarFichaTipo = async (tipo, dInicial, dFinal, nombreEmpresa) => {
    setMenuDescargaAbierto(null);
    setDescargando(true);
    try {
      await cargarLibsDescarga();
      const le = dInicial?.infoGeneral?.logoEmpresa || dFinal?.infoGeneral?.logoEmpresa || "";
      const lp = programa?.logoUrl || "";
      const prog = { ...(programa||{}), logoUrl: lp };
      let html;
      if (tipo === "mentoria") {
        html = buildFichaMentorHTML(dims, {...dInicial.infoGeneral,logoEmpresa:le}, dInicial.datosEntrada||{}, dInicial.indicadoresEntrada||{}, prog, null, null, null, null);
      } else if (tipo === "inicial") {
        html = buildFichaIndividualHTML(dims, {...dInicial.infoGeneral,logoEmpresa:le}, dInicial.datosEntrada||{}, dInicial.indicadoresEntrada||{}, prog, false);
      } else if (tipo === "final") {
        const datosF = Object.keys(dFinal.datosSalida||{}).length>0 ? dFinal.datosSalida : (dFinal.datosEntrada||{});
        const indsF  = Object.keys(dFinal.indicadoresSalida||{}).length>0 ? dFinal.indicadoresSalida : (dFinal.indicadoresEntrada||{});
        html = buildFichaIndividualHTML(dims, {...dFinal.infoGeneral,logoEmpresa:le}, datosF, indsF, prog, true);
      } else if (tipo === "comparativo") {
        html = buildComparativoHTML(dims, {...dInicial.infoGeneral,logoEmpresa:le}, dInicial.datosEntrada||{}, dFinal.datosSalida||dFinal.datosEntrada||{}, dInicial.indicadoresEntrada||{}, dFinal.indicadoresSalida||dFinal.indicadoresEntrada||{}, prog);
      }
      await descargarFichaPDF(html, { tipo, empresa: nombreEmpresa, programaId: programa.id, programaNombre: programa.nombre, diagId: (dInicial||dFinal)?.id });
    } catch(err) {
      alert("Error al generar la ficha: " + err.message);
    } finally {
      setDescargando(false);
    }
  };

  return (
    <div style={{ flex:1, padding:"28px 36px", overflowY:"auto" }}>
      <div style={{ maxWidth:960, margin:"0 auto" }}>
        <button onClick={onVolver} style={{ background:"transparent", border:"none", color:C.gris, fontSize:13, cursor:"pointer", marginBottom:20, padding:0, display:"flex", alignItems:"center", gap:6 }}>← Volver a programas</button>
        <div style={{ display:"flex", alignItems:"center", gap:18, marginBottom:28 }}>
          {programa.logoUrl ? (
            <img src={programa.logoUrl} alt={programa.nombre} style={{ height:56, objectFit:"contain", borderRadius:10, background:C.fondo, padding:6 }}/>
          ) : (
            <div style={{ width:56, height:56, borderRadius:10, background:`${programa.color||C.azul}18`, display:"flex", alignItems:"center", justifyContent:"center", fontSize:24, fontWeight:800, color:programa.color||C.azul }}>
              {programa.nombre.charAt(0)}
            </div>
          )}
          <div>
            <div style={{ fontSize:11, color:C.gris, textTransform:"uppercase", letterSpacing:2, marginBottom:2 }}>Programa</div>
            <h2 style={{ fontSize:26, fontWeight:800, color:C.oscuro, margin:0 }}>{programa.nombre}</h2>
            {programa.descripcion && <div style={{ fontSize:13, color:C.gris, marginTop:2 }}>{programa.descripcion}</div>}
          </div>
          {esAdmin && <button onClick={()=>setShowEditorContenido(true)} title="Editar dimensiones y preguntas del programa" style={{ marginLeft:"auto", marginRight:10, padding:"10px 16px", background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:10, color:C.gris, fontSize:13, fontWeight:700, cursor:"pointer" }}>⚙️ Editor de Contenido</button>}
          <a href="https://docs.google.com/spreadsheets/d/1E4x_1Ir2LmmlMQjfcwtytSt7SVVmxUJBCP0PO-NxN0k/edit" target="_blank" rel="noopener noreferrer" title="Abrir la planilla Indicadores DPL en Google Sheets" style={{ marginRight:10, padding:"10px 16px", background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:10, color:C.gris, fontSize:13, fontWeight:700, textDecoration:"none", display:"inline-block" }}>📗 Abrir Excel</a>
          {esAdmin && <button onClick={()=>setShowIndicadores(true)} title="Enviar los diagnósticos finales a la planilla del informe de cierre" style={{ marginRight:10, padding:"10px 16px", background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:10, color:C.gris, fontSize:13, fontWeight:700, cursor:"pointer" }}>📊 Indicadores de cierre</button>}
          {esAdmin && <button onClick={()=>setShowActualizacionMasiva(true)} title="Vincular diagnósticos existentes con la Base de Empresas" style={{ marginRight:10, padding:"10px 16px", background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:10, color:C.gris, fontSize:13, fontWeight:700, cursor:"pointer" }}>🔄 Actualizar desde Base</button>}
          {!esExterno && <button onClick={onNuevoDiag} disabled={dims.length===0} title={dims.length===0?"Este programa aún no tiene dimensiones configuradas":""} style={{ marginLeft:esAdmin?0:"auto", padding:"10px 20px", background:dims.length===0?C.grisCl:`linear-gradient(135deg,${C.verde},${C.azul})`, border:"none", borderRadius:10, color:"#fff", fontSize:13, fontWeight:700, cursor:dims.length===0?"not-allowed":"pointer" }}>+ Nueva empresa</button>}
        </div>
        {dims.length===0 && (
          <div style={{ background:"#FFF8EC", border:"1.5px solid #E8A020", borderRadius:12, padding:"16px 20px", marginBottom:24, display:"flex", alignItems:"center", gap:14 }}>
            <span style={{ fontSize:22 }}>⚙️</span>
            <div style={{ flex:1 }}>
              <div style={{ fontSize:14, fontWeight:700, color:"#7A5C00" }}>Este programa todavía no tiene dimensiones configuradas</div>
              <div style={{ fontSize:12.5, color:"#A07820", marginTop:2 }}>{esAdmin ? "Usa el Editor de Contenido para crear las dimensiones y preguntas antes de poder evaluar empresas." : "Contacta a un administrador para configurar este programa."}</div>
            </div>
            {esAdmin && <button onClick={()=>setShowEditorContenido(true)} style={{ padding:"9px 16px", background:"#E0A020", border:"none", borderRadius:8, color:"#fff", fontSize:12.5, fontWeight:700, cursor:"pointer", whiteSpace:"nowrap" }}>Configurar ahora</button>}
          </div>
        )}
        {toastPrograma && <div style={{ position:"fixed", bottom:24, right:24, background:toastPrograma.c, color:"#fff", padding:"12px 20px", borderRadius:8, fontSize:13, fontWeight:700, zIndex:700, boxShadow:"0 4px 20px rgba(0,0,0,0.2)" }}>{toastPrograma.msg}</div>}
        {showEditorContenido && <EditorContenido dims={dims} programaId={programa.configId || programa.id} onSave={async ()=>{ setShowEditorContenido(false); showTPrograma("✓ Cambios guardados"); await onDimsGuardados?.(); }} onClose={()=>setShowEditorContenido(false)}/>}
        {showIndicadores && <PanelIndicadoresCierre programa={programa} dims={dims} onGuardarWebhook={(u)=>onGuardarWebhook?.(u)} onClose={()=>setShowIndicadores(false)}/>}
        {showActualizacionMasiva && <PanelActualizacionMasiva programa={programa} dims={dims} onAplicar={(actualizaciones)=>{ onActualizarMasivo?.(actualizaciones); showTPrograma(`✓ ${actualizaciones.length} diagnóstico(s) actualizados`); }} onClose={()=>setShowActualizacionMasiva(false)}/>}
        {/* Stats */}
        <div style={{ display:"grid", gridTemplateColumns:"repeat(3,1fr)", gap:12, marginBottom:24 }}>
          {(() => {
            const dsTop = programa.diagnosticos||[];
            const totalDiag = dsTop.length;
            const empresasEvaluadas = [...new Set(dsTop.map(d=>d.infoGeneral?.empresa||""))].filter(Boolean).length;
            const empresasTop = [...new Set(dsTop.map(d=>d.infoGeneral?.empresa||""))];
            const conAmbos = empresasTop.filter(e=>dsTop.some(d=>d.infoGeneral?.empresa===e&&d.tipo==="entrada")&&dsTop.some(d=>d.infoGeneral?.empresa===e&&d.tipo==="salida")).length;
            const meta = programa.metaProveedores || 0;
            const pctMeta = meta>0 ? Math.round((empresasEvaluadas/meta)*100) : null;
            return (
              <>
                <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:12, padding:"16px 20px", textAlign:"center" }}>
                  <div style={{ fontSize:30, fontWeight:800, color:pColor }}>{totalDiag}</div>
                  <div style={{ fontSize:11, color:C.gris, fontWeight:600 }}>Diagnósticos totales</div>
                </div>
                <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:12, padding:"16px 20px", textAlign:"center" }}>
                  {meta>0 ? (
                    <>
                      <div style={{ display:"flex", alignItems:"baseline", justifyContent:"center", gap:5 }}>
                        <span style={{ fontSize:26, fontWeight:800, color:C.verde }}>{empresasEvaluadas}</span>
                        <span style={{ fontSize:15, fontWeight:700, color:C.grisCl }}>/ {meta}</span>
                      </div>
                      <div style={{ height:5, background:C.fondo, borderRadius:3, overflow:"hidden", margin:"7px 0 6px 0" }}>
                        <div style={{ width:`${Math.min(pctMeta,100)}%`, height:"100%", background:C.verde, borderRadius:3, transition:"width 0.4s" }}/>
                      </div>
                      <div style={{ fontSize:11, color:C.gris, fontWeight:600 }}>Proveedores evaluados · {pctMeta}% de la meta</div>
                    </>
                  ) : (
                    <>
                      <div style={{ fontSize:30, fontWeight:800, color:C.verde }}>{empresasEvaluadas}</div>
                      <div style={{ fontSize:11, color:C.gris, fontWeight:600 }}>Proveedores evaluados</div>
                    </>
                  )}
                </div>
                <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:12, padding:"16px 20px", textAlign:"center" }}>
                  <div style={{ fontSize:30, fontWeight:800, color:"#9B59B6" }}>{conAmbos}</div>
                  <div style={{ fontSize:11, color:C.gris, fontWeight:600 }}>Con entrada y salida</div>
                </div>
              </>
            );
          })()}
        </div>
        {/* Tabs Dashboard / Diagnósticos */}
        <div style={{ display:"flex", gap:8, marginBottom:20 }}>
          {[{k:"dashboard",l:"📊 Dashboard"},{k:"diagnosticos",l:"📋 Diagnósticos"}].map(t=>(
            <button key={t.k} onClick={()=>setVistaTab(t.k)} style={{ padding:"9px 20px", borderRadius:8, border:`2px solid ${vistaTab===t.k?pColor:C.borde}`, background:vistaTab===t.k?`${pColor}12`:"transparent", color:vistaTab===t.k?pColor:C.gris, fontWeight:700, fontSize:13, cursor:"pointer" }}>{t.l}</button>
          ))}
        </div>

        {/* ── DASHBOARD ── */}
        {vistaTab==="dashboard" && (() => {
          const ds = (filtroEmpresa==="todas"
            ? programa.diagnosticos||[]
            : (programa.diagnosticos||[]).filter(d=>d.infoGeneral?.empresa===filtroEmpresa));
          const dsAll = programa.diagnosticos||[];
          const todasEmpresas = [...new Set(dsAll.map(d=>d.infoGeneral?.empresa||"").filter(Boolean))];
          const empresas = [...new Set(ds.map(d=>d.infoGeneral?.empresa||"").filter(Boolean))];
          const provsConAmbos = empresas.filter(e=>ds.some(d=>d.infoGeneral?.empresa===e&&d.tipo==="entrada")&&ds.some(d=>d.infoGeneral?.empresa===e&&d.tipo==="salida"));

          const entradasConPG = ds.filter(d=>d.tipo==="entrada").map(d=>({
            empresa: d.infoGeneral?.empresa||"Sin nombre",
            consultor: d.infoGeneral?.consultor||"—",
            estado: d.infoGeneral?.estado||"Pendiente revisión",
            pg: pglobal(dims, d.datosEntrada||{}),
            pgS: (() => { const sal=mejorDiagnostico(ds.filter(x=>!x._borrador&&x.tipo==="salida"&&x.infoGeneral?.empresa===d.infoGeneral?.empresa)); if(!sal) return null; const src=Object.keys(sal.datosSalida||{}).length>0?sal.datosSalida:(sal.datosEntrada||{}); return pglobal(dims,src); })(),
            dims: dims.map(dim=>({ dim, val: pdim(dim, d.datosEntrada||{}) })),
            dimsS: (() => { const sal=mejorDiagnostico(ds.filter(x=>!x._borrador&&x.tipo==="salida"&&x.infoGeneral?.empresa===d.infoGeneral?.empresa)); if(!sal) return null; const src=Object.keys(sal.datosSalida||{}).length>0?sal.datosSalida:(sal.datosEntrada||{}); return dims.map(dim=>({ dim, val: pdim(dim, src) })); })(),
          })).filter(x=>x.pg!==null);

          const pgPromedio = entradasConPG.length ? entradasConPG.reduce((a,x)=>a+x.pg,0)/entradasConPG.length : null;
          const nivelPromedio = pgPromedio!==null?getNivel(pgPromedio):null;

          // ── Cobertura vs. meta del programa ──────────────────────────────
          // La meta (metaProveedores) es un dato del PROGRAMA, no de los proveedores ya cargados.
          // Solo se usa para este indicador de cobertura; el resto del dashboard (radar, heatmap,
          // distribución de niveles, etc.) sigue calculándose únicamente sobre proveedores con diagnóstico.
          const totalPregDash = dims.reduce((a,d)=>a+d.preguntas.length,0);
          const empresasRegistradas = [...new Set(ds.filter(d=>d.tipo==="entrada").map(d=>d.infoGeneral?.empresa||"").filter(Boolean))];
          const totalRegistrados = empresasRegistradas.length;
          const pendientesDiag = ds.filter(d=>d.tipo==="entrada").filter(d=>{
            const respondidas = Object.keys(d.datosEntrada||{}).length;
            return d._borrador || respondidas < totalPregDash;
          });
          const metaProveedores = programa.metaProveedores || 0;
          const porRegistrar = metaProveedores > 0 ? Math.max(0, metaProveedores - totalRegistrados) : null;
          const pctCobertura = metaProveedores > 0 ? Math.round((totalRegistrados/metaProveedores)*100) : null;

          const dimPromedios = dims.map(dim=>{
            const vals = ds.filter(d=>d.tipo==="entrada").map(d=>pdim(dim,d.datosEntrada||{})).filter(v=>v!==null);
            return { dim, prom: vals.length?vals.reduce((a,b)=>a+b,0)/vals.length:null };
          });
          const mejorDim = [...dimPromedios].filter(x=>x.prom!==null).sort((a,b)=>b.prom-a.prom)[0];
          const peorDim  = [...dimPromedios].filter(x=>x.prom!==null).sort((a,b)=>a.prom-b.prom)[0];

          // Función exportar dashboard
          const exportarDashboard = async () => {
            const fecha = new Date().toLocaleDateString("es-CL", { day:"2-digit", month:"long", year:"numeric" });
            const logoB64 = CIDERE_LOGO_B64;

            // Convertir logo del programa a base64 (preserva transparencia PNG)
            const urlToB64 = async (url) => {
              if (!url || url.startsWith("data:")) return url;
              try {
                const r = await fetch(url);
                const b = await r.blob();
                return new Promise(res => { const fr = new FileReader(); fr.onload = () => res(fr.result); fr.readAsDataURL(b); });
              } catch(e) { return url; }
            };
            const logoPrograma = await urlToB64(programa.logoUrl);

            // Captura estática del mapa Leaflet ya renderizado en pantalla (el PDF no puede tener mapas interactivos)
            let mapaImgDataUrl = null;
            try {
              await cargarLibsDescarga();
              const mapEl = document.getElementById("mapa-leaflet-live");
              if (mapEl && window.html2canvas) {
                const canvasMapa = await window.html2canvas(mapEl, { useCORS:true, scale:2, backgroundColor:"#ffffff", logging:false });
                mapaImgDataUrl = canvasMapa.toDataURL("image/png");
              }
            } catch(e) { /* si falla la captura, el PDF se genera igual sin el mapa */ }

            // ── Datos ─────────────────────────────────────────────────────────
            const totalProv = entradasConPG.length;
            const pgProm = pgPromedio !== null ? a5to100(pgPromedio) : null;
            const nivProm = nivelPromedio;
            const conFinal = provsConAmbos.length;
            const sorted = [...entradasConPG].sort((a,b) => b.pg - a.pg);

            const conteoNiv = {};
            NV_CFG.forEach(n => conteoNiv[n.label] = { count:0, color:n.color });
            entradasConPG.forEach(p => { const nv=getNivel(p.pg); conteoNiv[nv.label].count++; });

            // ── CSS ───────────────────────────────────────────────────────────
            const CSS = `
              @page { size:A4 landscape; margin:0; }
              *{ box-sizing:border-box; -webkit-print-color-adjust:exact!important; print-color-adjust:exact!important; color-adjust:exact!important; margin:0; padding:0; }
              html,body{ font-family:'Segoe UI',Arial,sans-serif; color:#1C2B3A; font-size:10.5px; background:#EAEFF4; }
              .pg{ width:297mm; min-height:210mm; background:#EAEFF4; padding:6mm 7mm; page-break-after:always; break-after:page; display:flex; flex-direction:column; gap:8px; }
              .pg:last-child{ page-break-after:avoid; break-after:avoid; }
              .card{ background:#fff; border-radius:10px; padding:13px 15px; }
              .lbl{ font-size:8px; font-weight:700; color:#8A9BB0; text-transform:uppercase; letter-spacing:1px; margin-bottom:8px; }
              @media screen{ body{ padding:8mm; } .pg{ margin-bottom:8mm; box-shadow:0 4px 24px rgba(0,0,0,0.12); } }
              @media print{ html,body{ background:#EAEFF4; } }
            `;

            // ── SVG helpers ───────────────────────────────────────────────────

            // Gauge
            const gauge = (val, color, txt) => {
              const S=156, cx=S/2, cy=S*0.54, r=S*0.36, sw=S*0.075;
              const rad = d => d*Math.PI/180;
              const px = a => cx + r*Math.cos(rad(a));
              const py = a => cy + r*Math.sin(rad(a));
              const sa=-210, ea=30, range=240;
              const fa = val!==null ? sa+(val/100)*range : sa;
              const lg = val!==null && (val/100)*range>180 ? 1:0;
              return `<svg width="${S}" height="${S*0.66}" viewBox="0 0 ${S} ${S*0.7}" xmlns="http://www.w3.org/2000/svg">
                <path d="M${px(sa)} ${py(sa)} A${r} ${r} 0 1 1 ${px(ea)} ${py(ea)}" fill="none" stroke="#EEF3F8" stroke-width="${sw}" stroke-linecap="round"/>
                ${val!==null?`<path d="M${px(sa)} ${py(sa)} A${r} ${r} 0 ${lg} 1 ${px(fa)} ${py(fa)}" fill="none" stroke="${color}" stroke-width="${sw}" stroke-linecap="round"/>`:""}
                <text x="${cx}" y="${cy+6}" text-anchor="middle" font-size="${S*0.16}" font-weight="800" font-family="Segoe UI,Arial" fill="${color}">${txt||"—"}</text>
              </svg>`;
            };

            // Donut
            const donut = () => {
              const cx=65,cy=65,r=48,ir=30;
              let ang=-90;
              const slices = NV_CFG.filter(n=>conteoNiv[n.label].count>0).map(n=>{
                const pct=conteoNiv[n.label].count/totalProv;
                const a1=ang, a2=ang+pct*360; ang=a2;
                const rad=d=>d*Math.PI/180;
                const x1=cx+r*Math.cos(rad(a1)),y1=cy+r*Math.sin(rad(a1));
                const x2=cx+r*Math.cos(rad(a2)),y2=cy+r*Math.sin(rad(a2));
                return `<path d="M${cx} ${cy} L${x1} ${y1} A${r} ${r} 0 ${pct>.5?1:0} 1 ${x2} ${y2} Z" fill="${n.color}"/>`;
              });
              return `<svg width="130" height="130" viewBox="0 0 130 130" xmlns="http://www.w3.org/2000/svg">
                ${slices.join("")}
                <circle cx="${cx}" cy="${cy}" r="${ir}" fill="#fff"/>
                <text x="${cx}" y="${cy-4}" text-anchor="middle" font-size="17" font-weight="800" font-family="Segoe UI,Arial" fill="#1C2B3A">${totalProv}</text>
                <text x="${cx}" y="${cy+12}" text-anchor="middle" font-size="8" font-family="Segoe UI,Arial" fill="#8A9BB0">total</text>
              </svg>`;
            };

            // Tabla de proveedores (solo nombre y puntaje base) — filas más espaciadas y legibles
            const tablaFilasArr = [...entradasConPG].sort((a,b)=>a.empresa.localeCompare(b.empresa,"es",{sensitivity:"base",numeric:true})).map((p,i)=>{
              const nv=getNivel(p.pg);
              const celdasDim = p.dims.map(({val})=>{ const n=val!==null?getNivel(val):null; return `<td style="padding:11px 6px;text-align:center;font-size:13px;font-weight:700;color:${n?n.color:"#B0BCC8"};">${fmtPunt(val)}</td>`; }).join("");
              return `<tr style="border-bottom:1px solid #F0F4F8;${i%2===0?"":"background:#FAFBFD"}">
                <td style="padding:11px 16px;font-size:13px;font-weight:600;">${p.empresa}</td>
                ${celdasDim}
                <td style="padding:11px 12px;text-align:center;font-size:14px;font-weight:800;color:${nv.color};">${fmtPunt(p.pg,2)}</td>
              </tr>`;
            });

            // Header de página (logo sin fondo blanco en el logo del programa)
            const hdr = (title) => `
              <div style="background:#1A2E45;border-radius:10px;padding:9px 16px;display:flex;justify-content:space-between;align-items:center;flex-shrink:0;">
                <div style="display:flex;align-items:center;gap:11px;">
                  <img src="${logoB64}" style="height:26px;object-fit:contain;" alt="CIDERE"/>
                  ${logoPrograma?`<div style="width:1px;height:26px;background:rgba(255,255,255,0.18)"></div>
                  <img src="${logoPrograma}" style="height:26px;object-fit:contain;" alt="${programa.nombre}"/>`:""}
                  <div style="border-left:1px solid rgba(255,255,255,0.15);padding-left:11px;">
                    <div style="font-size:12px;font-weight:800;color:#fff;letter-spacing:0.5px;">${title.toUpperCase()}</div>
                    <div style="font-size:8px;color:#90C8F0;margin-top:1px;">${programa.nombre}</div>
                  </div>
                </div>
                <div style="font-size:8.5px;color:#90C8F0;">${fecha}</div>
              </div>`;

            // ══════════════════════════════════════════════════════════════════
            // PÁGINA 1: PORTADA
            // ══════════════════════════════════════════════════════════════════
            const pag1 = `
            <div class="pg" style="background:linear-gradient(145deg,#0D1B2A 0%,#1A3A52 60%,${pColor} 100%);padding:0;position:relative;overflow:hidden;justify-content:center;align-items:center;gap:0;">

              <!-- Anillos decorativos -->
              <div style="position:absolute;width:380px;height:380px;border-radius:50%;border:1px solid rgba(255,255,255,0.04);top:-80px;right:-80px;pointer-events:none;"></div>
              <div style="position:absolute;width:220px;height:220px;border-radius:50%;border:1px solid rgba(255,255,255,0.07);top:0px;right:0px;pointer-events:none;"></div>
              <div style="position:absolute;width:500px;height:500px;border-radius:50%;border:1px solid rgba(255,255,255,0.03);bottom:-200px;left:-150px;pointer-events:none;"></div>

              <!-- Contenido principal centrado -->
              <div style="z-index:1;text-align:center;padding:18mm 24mm;">

                <!-- Logos: sin fondo, solo la imagen -->
                <div style="display:flex;justify-content:center;align-items:center;gap:18px;margin-bottom:30px;">
                  <img src="${logoB64}" style="height:46px;object-fit:contain;" alt="CIDERE"/>
                  ${logoPrograma?`
                    <div style="width:1px;height:46px;background:rgba(255,255,255,0.18);"></div>
                    <img src="${logoPrograma}" style="height:46px;object-fit:contain;" alt="${programa.nombre}"/>
                  `:""}
                </div>

                <!-- Separador -->
                <div style="width:48px;height:3px;background:${pColor};border-radius:2px;margin:0 auto 24px auto;"></div>

                <!-- Títulos -->
                <div style="font-size:9.5px;color:rgba(255,255,255,0.4);text-transform:uppercase;letter-spacing:4px;margin-bottom:10px;">Informe Ejecutivo de Resultados</div>
                <div style="font-size:38px;font-weight:800;color:#fff;line-height:1.1;margin-bottom:10px;letter-spacing:-0.5px;">${programa.nombre}</div>
                <div style="font-size:15px;color:rgba(255,255,255,0.5);margin-bottom:36px;font-weight:400;">Diagnóstico de Capacidades Empresariales</div>

                <!-- Métricas en portada -->
                <div style="display:inline-flex;border-radius:12px;overflow:hidden;background:rgba(255,255,255,0.06);border:1px solid rgba(255,255,255,0.09);">
                  ${[
                    {l:"Proveedores",    v:totalProv,                             c:"#fff"},
                    {l:"Puntaje promedio", v:fmtPunt(pgPromedio,2),        c:nivProm?.color||"#fff"},
                    {l:"Nivel promedio",   v:nivProm?.label||"—",                 c:nivProm?.color||"#fff"},
                    {l:"Con resultado final", v:conFinal,                         c:"#3BAD8A"},
                  ].map((k,i)=>`
                    <div style="padding:14px 22px;${i>0?"border-left:1px solid rgba(255,255,255,0.09);":""}">
                      <div style="font-size:7.5px;color:rgba(255,255,255,0.38);text-transform:uppercase;letter-spacing:1.2px;margin-bottom:5px;">${k.l}</div>
                      <div style="font-size:24px;font-weight:800;color:${k.c};line-height:1;">${k.v}</div>
                    </div>`).join("")}
                </div>
              </div>

              <!-- Pie -->
              <div style="position:absolute;bottom:0;left:0;right:0;padding:10px 16px;display:flex;justify-content:space-between;border-top:1px solid rgba(255,255,255,0.07);">
                <span style="font-size:8.5px;color:rgba(255,255,255,0.25);">CIDERE Biobío · Confidencial</span>
                <span style="font-size:8.5px;color:rgba(255,255,255,0.25);">${fecha}</span>
              </div>
            </div>`;

            // ══════════════════════════════════════════════════════════════════
            // PÁGINA 2: RESUMEN EJECUTIVO
            // ══════════════════════════════════════════════════════════════════
            const pag2 = `
            <div class="pg">
              ${hdr("Resumen Ejecutivo")}

              <!-- KPIs: 6 tarjetas grandes y legibles -->
              <div style="display:grid;grid-template-columns:repeat(6,1fr);gap:8px;flex-shrink:0;">
                ${[
                  {l:"Proveedores",         v:totalProv,                              c:pColor,              sub:"evaluados"},
                  {l:"Puntaje promedio",    v:fmtPunt(pgPromedio,2),           c:nivProm?.color||"#999", sub:nivProm?.label||""},
                  {l:"Con resultado final", v:conFinal,                               c:"#3BAD8A",           sub:totalProv-conFinal+" pendientes"},
                  {l:"Dimensiones",         v:dims.length,                            c:"#9B59B6",           sub:"áreas evaluadas"},
                  {l:"Mejor dimensión",     v:mejorDim?mejorDim.dim.nombre:"—",       c:"#3BAD8A",           sub:mejorDim?fmtPunt(mejorDim.prom):""},
                  {l:"A reforzar",          v:peorDim?peorDim.dim.nombre:"—",         c:"#E74C3C",           sub:peorDim?fmtPunt(peorDim.prom):""},
                ].map(k=>`
                  <div class="card" style="border-top:4px solid ${k.c};padding:14px 12px;text-align:center;">
                    <div style="font-size:10px;font-weight:700;color:#8A9BB0;text-transform:uppercase;letter-spacing:.8px;margin-bottom:7px;">${k.l}</div>
                    <div style="font-size:${k.v.toString().length>7?"15px":k.v.toString().length>4?"22px":"30px"};font-weight:800;color:${k.c};line-height:1.15;word-break:break-word;">${k.v}</div>
                    ${k.sub?`<div style="font-size:10px;color:#8A9BB0;margin-top:5px;">${k.sub}</div>`:""}
                  </div>`).join("")}
              </div>

              <!-- Cobertura del Programa vs. meta -->
              ${metaProveedores>0 ? `
              <div class="card" style="flex-shrink:0;display:flex;align-items:center;gap:20px;">
                <div style="flex-shrink:0;">
                  <div class="lbl" style="margin-bottom:4px;">COBERTURA DEL PROGRAMA</div>
                  <div style="display:flex;align-items:baseline;gap:6px;">
                    <span style="font-size:26px;font-weight:800;color:${pColor};">${totalRegistrados}</span>
                    <span style="font-size:14px;font-weight:700;color:#8A9BB0;">/ ${metaProveedores}</span>
                    <span style="font-size:14px;font-weight:800;color:${pColor};">(${Math.round((totalRegistrados/metaProveedores)*100)}%)</span>
                  </div>
                </div>
                <div style="flex:1;">
                  <div style="height:10px;background:#EEF3F8;border-radius:5px;overflow:hidden;">
                    <div style="height:100%;width:${Math.min(Math.round((totalRegistrados/metaProveedores)*100),100)}%;background:${pColor};border-radius:5px;"></div>
                  </div>
                </div>
                <div style="display:flex;gap:20px;flex-shrink:0;">
                  <div style="text-align:center;">
                    <div style="font-size:18px;font-weight:800;color:#E8A020;">${pendientesDiag.length}</div>
                    <div style="font-size:8.5px;color:#8A9BB0;">Registrados<br/>sin completar</div>
                  </div>
                  <div style="text-align:center;">
                    <div style="font-size:18px;font-weight:800;color:#8A9BB0;">${porRegistrar}</div>
                    <div style="font-size:8.5px;color:#8A9BB0;">Por sumar<br/>al sistema</div>
                  </div>
                </div>
              </div>` : ""}

              <!-- Fila principal: 3 columnas -->
              <div style="display:grid;grid-template-columns:200px 1fr 1fr;gap:9px;flex:1;min-height:0;">

                <!-- Gauge + escala -->
                <div class="card" style="display:flex;flex-direction:column;align-items:center;justify-content:space-between;padding:14px 12px;">
                  <div style="font-size:10px;font-weight:700;color:#8A9BB0;text-transform:uppercase;letter-spacing:.8px;text-align:center;margin-bottom:6px;">Madurez general</div>
                  <div>
                    ${gauge(pgProm, nivProm?.color||"#999", fmtPunt(pgPromedio,2))}
                    <div style="text-align:center;font-size:15px;font-weight:800;color:${nivProm?.color||"#999"};margin-top:-2px;">${nivProm?.label||"—"}</div>
                  </div>
                  <div style="width:100%;margin-top:12px;">
                    ${NV_CFG.map(n=>`<div style="display:flex;align-items:center;gap:6px;margin-bottom:6px;">
                      <div style="width:10px;height:10px;border-radius:3px;background:${n.color};flex-shrink:0;"></div>
                      <span style="font-size:10.5px;color:#2A3A4A;font-weight:600;">${n.label}</span>
                      <span style="font-size:10px;color:#8A9BB0;margin-left:auto;font-weight:700;">${conteoNiv[n.label]?.count||0}</span>
                    </div>`).join("")}
                  </div>
                </div>

                <!-- Donut + distribución -->
                <div class="card" style="display:flex;flex-direction:column;">
                  <div style="font-size:10px;font-weight:700;color:#8A9BB0;text-transform:uppercase;letter-spacing:.8px;margin-bottom:10px;">Distribución por nivel de madurez</div>
                  <div style="display:flex;align-items:center;gap:16px;flex:1;">
                    ${donut()}
                    <div style="flex:1;">
                      ${NV_CFG.filter(n=>conteoNiv[n.label]?.count>0).map(n=>{
                        const cnt=conteoNiv[n.label].count;
                        const pct=Math.round((cnt/(totalProv||1))*100);
                        return `<div style="margin-bottom:10px;">
                          <div style="display:flex;justify-content:space-between;margin-bottom:4px;">
                            <span style="font-size:11px;font-weight:600;">${n.label}</span>
                            <span style="font-size:11px;font-weight:700;color:${n.color};">${cnt} · ${pct}%</span>
                          </div>
                          <div style="height:8px;background:#EEF3F8;border-radius:4px;overflow:hidden;">
                            <div style="width:${pct}%;height:100%;background:${n.color};border-radius:4px;"></div>
                          </div>
                        </div>`;
                      }).join("")}
                    </div>
                  </div>
                </div>

                <!-- Fortalezas y brechas -->
                <div class="card" style="display:flex;flex-direction:column;gap:14px;">
                  <div>
                    <div style="font-size:10px;font-weight:700;color:#3BAD8A;text-transform:uppercase;letter-spacing:.8px;margin-bottom:8px;">✓ Dimensiones más fuertes</div>
                    ${[...dimPromedios].filter(x=>x.prom!==null).sort((a,b)=>b.prom-a.prom).slice(0,3).map(({dim,prom})=>
                      `<div style="display:flex;justify-content:space-between;align-items:center;padding:8px 0;border-bottom:1px solid #F5F8FC;">
                        <span style="font-size:11.5px;">${dim.nombre}</span>
                        <span style="font-size:13px;font-weight:800;color:#3BAD8A;">${fmtPunt(prom)}</span>
                      </div>`).join("")}
                  </div>
                  <div>
                    <div style="font-size:10px;font-weight:700;color:#E74C3C;text-transform:uppercase;letter-spacing:.8px;margin-bottom:8px;">▲ Dimensiones a reforzar</div>
                    ${[...dimPromedios].filter(x=>x.prom!==null).sort((a,b)=>a.prom-b.prom).slice(0,3).map(({dim,prom})=>
                      `<div style="display:flex;justify-content:space-between;align-items:center;padding:8px 0;border-bottom:1px solid #F5F8FC;">
                        <span style="font-size:11.5px;">${dim.nombre}</span>
                        <span style="font-size:13px;font-weight:800;color:#E74C3C;">${fmtPunt(prom)}</span>
                      </div>`).join("")}
                  </div>
                </div>
              </div>
            </div>`;

            // ══════════════════════════════════════════════════════════════════
            // PÁGINA 3: ESTADO DE COBERTURA Y ALERTAS
            // ══════════════════════════════════════════════════════════════════
            const alertasCriticas = [];
            entradasConPG.forEach(p => {
              const diag = ds.find(x=>x.tipo==="entrada"&&x.infoGeneral?.empresa===p.empresa);
              dims.forEach(d => {
                const prom = pdim(d, diag?.datosEntrada||{});
                if (prom !== null && a5to100(prom) < 30) {
                  alertasCriticas.push({ empresa:p.empresa, tipo:"dimension", detalle:`${d.nombre}: ${fmtPunt(prom)}` });
                }
              });
              if (diag) {
                const respondidas = Object.keys(diag.datosEntrada||{}).length;
                if (respondidas < totalPregDash) alertasCriticas.push({ empresa:p.empresa, tipo:"incompleto", detalle:`${respondidas}/${totalPregDash} preguntas respondidas` });
              }
            });

            const nivelesPorDimHTML = dims.map(d => {
              const conteo = {}; NV_CFG.forEach(n=>conteo[n.label]=0);
              let totalConDatos = 0;
              entradasConPG.forEach(p => {
                const diag = ds.find(x=>x.tipo==="entrada"&&x.infoGeneral?.empresa===p.empresa);
                const prom = diag ? pdim(d, diag.datosEntrada||{}) : null;
                if (prom!==null) { totalConDatos++; const nv=getNivel(prom); conteo[nv.label]=(conteo[nv.label]||0)+1; }
              });
              const total = totalConDatos||1;
              return `<div style="margin-bottom:11px;">
                <div style="display:flex;justify-content:space-between;margin-bottom:3px;">
                  <span style="font-size:10.5px;font-weight:600;">${d.nombre}</span>
                  <span style="font-size:9px;color:#8A9BB0;">${totalConDatos} prov.</span>
                </div>
                <div style="display:flex;height:14px;border-radius:7px;overflow:hidden;gap:1px;">
                  ${NV_CFG.map(nv=>{
                    const cnt=conteo[nv.label]||0; const pct=Math.round((cnt/total)*100);
                    if(!cnt) return "";
                    return `<div style="width:${pct}%;background:${nv.color};display:flex;align-items:center;justify-content:center;">${pct>12?`<span style="font-size:8px;color:#fff;font-weight:700;">${pct}%</span>`:""}</div>`;
                  }).join("")}
                </div>
              </div>`;
            }).join("");

            const pagEstado = `
            <div class="pg">
              ${hdr("Estado de Cobertura y Alertas")}

              <div class="card" style="flex-shrink:0;">
                <div class="lbl" style="color:#E74C3C;">🚨 ALERTAS CRÍTICAS</div>
                ${alertasCriticas.length===0
                  ? `<div style="display:flex;align-items:center;gap:8px;padding:10px 12px;background:#EAF7F2;border-radius:8px;"><span style="font-size:14px;">✓</span><span style="font-size:11px;color:#16A085;font-weight:600;">Sin alertas críticas registradas</span></div>`
                  : alertasCriticas.slice(0,15).map(a=>`
                    <div style="display:flex;align-items:center;gap:9px;padding:7px 10px;background:${a.tipo==="incompleto"?"#FFF8EC":"#FFF0F0"};border-radius:6px;margin-bottom:5px;">
                      <div style="width:6px;height:6px;border-radius:50%;background:${a.tipo==="incompleto"?"#E8A020":"#E74C3C"};flex-shrink:0;"></div>
                      <span style="font-size:9.5px;font-weight:700;color:#1C2B3A;">${a.empresa}</span>
                      <span style="font-size:9px;color:#8A9BB0;">·</span>
                      <span style="font-size:9px;color:${a.tipo==="incompleto"?"#A07820":"#C0392B"};">${a.tipo==="incompleto"?"Incompleto":"Crítico"} — ${a.detalle}</span>
                    </div>`).join("")
                }
                ${alertasCriticas.length>15?`<div style="font-size:8.5px;color:#8A9BB0;margin-top:4px;">...y ${alertasCriticas.length-15} alertas más</div>`:""}
              </div>

              <!-- Distribución de Niveles por Dimensión -->
              <div class="card" style="flex:1;min-height:0;overflow:auto;">
                <div class="lbl">📊 DISTRIBUCIÓN DE NIVELES POR DIMENSIÓN</div>
                ${nivelesPorDimHTML}
                <div style="display:flex;gap:10px;flex-wrap:wrap;margin-top:6px;padding-top:7px;border-top:1px solid #F0F4F8;">
                  ${NV_CFG.map(n=>`<div style="display:flex;align-items:center;gap:4px;"><div style="width:8px;height:8px;border-radius:2px;background:${n.color};"></div><span style="font-size:8.5px;color:#8A9BB0;">${n.label}</span></div>`).join("")}
                </div>
              </div>
            </div>`;

            // ══════════════════════════════════════════════════════════════════
            // PÁGINA 4: DISTRIBUCIÓN GEOGRÁFICA Y POR RUBRO
            // ══════════════════════════════════════════════════════════════════
            const regMapPdf = {};
            entradasConPG.forEach(p => {
              const diag = ds.find(x=>x.tipo==="entrada"&&x.infoGeneral?.empresa===p.empresa);
              const region = diag?.infoGeneral?.region||"Sin región";
              const pais = diag?.infoGeneral?.pais||"Chile";
              if (!regMapPdf[region]) regMapPdf[region] = { count:0, pgs:[], paises:{} };
              regMapPdf[region].count++; regMapPdf[region].pgs.push(p.pg);
              regMapPdf[region].paises[pais] = (regMapPdf[region].paises[pais]||0)+1;
            });
            const regionesPdf = Object.entries(regMapPdf).map(([nombre,v])=>({
              nombre, pais: Object.entries(v.paises).sort((a,b)=>b[1]-a[1])[0]?.[0]||"Chile",
              count: v.count, prom: v.pgs.reduce((a,b)=>a+b,0)/v.pgs.length
            })).sort((a,b)=>b.count-a.count);
            const maxCountRegion = Math.max(...regionesPdf.map(r=>r.count),1);

            const rubrosPdf = [...new Set(entradasConPG.map(p=>{
              const d=ds.find(x=>x.tipo==="entrada"&&x.infoGeneral?.empresa===p.empresa);
              return normalizarRubro(d?.infoGeneral?.rubro);
            }))];

            const pagGeo = (regionesPdf.length>=2 || rubrosPdf.length>=2) ? `
            <div class="pg">
              ${hdr("Distribución Geográfica y por Rubro")}
              <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;flex:1;min-height:0;">

                <!-- Distribución Geográfica -->
                <div class="card" style="overflow:auto;">
                  <div class="lbl">🌎 DISTRIBUCIÓN GEOGRÁFICA</div>
                  ${regionesPdf.length<2 ? `<div style="font-size:10px;color:#8A9BB0;">Sin datos suficientes de región.</div>` :
                    regionesPdf.map(r=>{
                      const n=getNivel(r.prom), pct=a5to100(r.prom), barW=Math.round((r.count/maxCountRegion)*100);
                      return `<div style="margin-bottom:10px;">
                        <div style="display:flex;justify-content:space-between;margin-bottom:3px;">
                          <span style="font-size:10px;font-weight:600;">${r.nombre} <span style="color:#8A9BB0;font-weight:400;">· ${r.pais}</span></span>
                          <span style="font-size:9.5px;"><b>${r.count}</b> prov. · <b style="color:${n.color}">${fmtPunt(r.prom,2)}</b></span>
                        </div>
                        <div style="height:9px;background:#EEF3F8;border-radius:5px;overflow:hidden;">
                          <div style="width:${barW}%;height:100%;background:${n.color};border-radius:5px;opacity:.85;"></div>
                        </div>
                      </div>`;
                    }).join("")
                  }
                  ${mapaImgDataUrl ? `
                  <div style="margin-top:10px;padding-top:10px;border-top:1px solid #F0F4F8;">
                    <img src="${mapaImgDataUrl}" style="width:100%;height:auto;border-radius:8px;border:1px solid #DDE6EF;display:block;"/>
                    <div style="display:flex;gap:10px;margin-top:8px;flex-wrap:wrap;">
                      ${[["Bajo (0-40%)","#E74C3C"],["Medio (41-70%)","#D4AC0D"],["Alto (71-100%)","#3BAD8A"]].map(([l,c])=>`
                        <div style="display:flex;align-items:center;gap:4px;">
                          <div style="width:9px;height:9px;border-radius:50%;background:${c};border:1.5px solid #fff;box-shadow:0 1px 3px rgba(0,0,0,0.2);"></div>
                          <span style="font-size:8.5px;color:#637D92;">${l}</span>
                        </div>`).join("")}
                      <div style="display:flex;align-items:center;gap:4px;">
                        <div style="display:flex;gap:2px;align-items:center;">
                          <div style="width:6px;height:6px;border-radius:50%;background:#8A9BB0;"></div>
                          <div style="width:10px;height:10px;border-radius:50%;background:#8A9BB0;"></div>
                          <div style="width:14px;height:14px;border-radius:50%;background:#8A9BB0;"></div>
                        </div>
                        <span style="font-size:8.5px;color:#637D92;">= N° de proveedores</span>
                      </div>
                    </div>
                  </div>` : ""}
                </div>

                <!-- Cruce por Rubro y Dimensión -->
                <div class="card" style="padding:0;overflow:auto;">
                  <div class="lbl" style="padding:13px 15px 0 15px;">🔥 CRUCE POR RUBRO Y DIMENSIÓN</div>
                  ${rubrosPdf.length<2 ? `<div style="font-size:10px;color:#8A9BB0;padding:0 15px 13px 15px;">Sin datos suficientes de rubro.</div>` : `
                  <table style="width:100%;border-collapse:collapse;margin-top:8px;">
                    <thead><tr style="background:#F5F8FB;">
                      <th style="padding:6px 10px;text-align:left;font-size:8px;color:#8A9BB0;font-weight:700;">Macrocategoría</th>
                      ${dims.map(d=>`<th style="padding:6px 4px;text-align:center;font-size:7.5px;color:#8A9BB0;font-weight:700;">${d.nombre.length>10?d.nombre.slice(0,9)+"…":d.nombre}</th>`).join("")}
                    </tr></thead>
                    <tbody>
                      ${rubrosPdf.map(rubro=>{
                        const provRubro = entradasConPG.filter(p=>{
                          const d=ds.find(x=>x.tipo==="entrada"&&x.infoGeneral?.empresa===p.empresa);
                          return normalizarRubro(d?.infoGeneral?.rubro)===rubro;
                        });
                        return `<tr style="border-top:1px solid #F0F4F8;">
                          <td style="padding:6px 10px;font-size:9px;font-weight:600;">${rubro}<div style="font-size:7.5px;color:#8A9BB0;font-weight:400;">${provRubro.length} prov.</div></td>
                          ${dims.map(d=>{
                            const vals = provRubro.map(p=>{
                              const diag=ds.find(x=>x.tipo==="entrada"&&x.infoGeneral?.empresa===p.empresa);
                              return pdim(d,diag?.datosEntrada||{});
                            }).filter(v=>v!==null);
                            const prom = vals.length ? vals.reduce((a,b)=>a+b,0)/vals.length : null;
                            const n = prom!==null?getNivel(prom):null; const pct=prom!==null?a5to100(prom):null;
                            return `<td style="padding:6px 4px;text-align:center;">${n?`<span style="font-size:9px;font-weight:800;color:${n.color};background:${n.color}18;padding:2px 5px;border-radius:4px;">${fmtPunt(prom)}</span>`:`<span style="color:#DDE6EF;">—</span>`}</td>`;
                          }).join("")}
                        </tr>`;
                      }).join("")}
                    </tbody>
                  </table>`}
                </div>
              </div>
            </div>` : "";

            // ══════════════════════════════════════════════════════════════════
            // PÁGINA(S) FINAL(ES): TABLA COMPLETA DE PROVEEDORES
            // Con el nuevo espaciado más legible, se reparte en varias páginas si no cabe en una sola
            // ══════════════════════════════════════════════════════════════════
            const FILAS_POR_PAGINA = 16;
            const totalPaginasTabla = Math.max(1, Math.ceil(tablaFilasArr.length / FILAS_POR_PAGINA));
            const pagsTabla = [];
            for (let p=0; p<totalPaginasTabla; p++) {
              const chunk = tablaFilasArr.slice(p*FILAS_POR_PAGINA, (p+1)*FILAS_POR_PAGINA).join("");
              const tituloPagina = totalPaginasTabla>1 ? `Tabla de Proveedores (${p+1}/${totalPaginasTabla})` : "Tabla de Proveedores";
              pagsTabla.push(`
              <div class="pg">
                ${hdr(tituloPagina)}

                <div class="card" style="padding:0;overflow:hidden;flex:1;display:flex;flex-direction:column;">
                  <table style="width:100%;border-collapse:collapse;">
                    <thead><tr style="background:#F5F8FB;">
                      <th style="padding:13px 16px;text-align:left;font-size:10px;color:#8A9BB0;font-weight:700;letter-spacing:.5px;">PROVEEDOR</th>
                      ${dims.map(dm=>`<th style="padding:13px 6px;text-align:center;font-size:8.5px;color:#8A9BB0;font-weight:700;letter-spacing:.3px;line-height:1.2;">${dm.nombre.toUpperCase()}</th>`).join("")}
                      <th style="padding:13px 12px;text-align:center;font-size:10px;color:#8A9BB0;font-weight:700;letter-spacing:.5px;">PUNTAJE GENERAL</th>
                    </tr></thead>
                    <tbody>${chunk}</tbody>
                  </table>
                </div>
              </div>`);
            }
            const pag3 = pagsTabla.join("");

            const html = `<!DOCTYPE html><html lang="es"><head><meta charset="UTF-8"/>
              <title>Informe – ${programa.nombre}</title>
              <style>${CSS}</style>
            </head><body>${pag1}${pag2}${pagEstado}${pagGeo}${pag3}</body></html>`;

            try {
              await descargarFichaPDF(html, { tipo:"dashboard", empresa: programa.nombre, programaId: programa.id, programaNombre: programa.nombre, pageSelector:".pg", orientacion:"landscape" });
            } catch(err) { alert("Error al generar el PDF del dashboard: " + err.message); }
          };



          return (
            <div>
              {/* Tooltip global */}
              {tooltip && (
                <div style={{position:"fixed",left:tooltip.x+12,top:tooltip.y-8,background:"rgba(26,46,69,0.95)",color:"#fff",padding:"6px 10px",borderRadius:7,fontSize:11,fontWeight:600,zIndex:999,pointerEvents:"none",boxShadow:"0 4px 12px rgba(0,0,0,0.3)",maxWidth:200,lineHeight:1.4}}>
                  {tooltip.text}
                </div>
              )}

              {entradasConPG.length===0 ? (
                <div style={{ background:C.blanco, border:`2px dashed ${C.borde}`, borderRadius:14, padding:48, textAlign:"center" }}>
                  <div style={{ fontSize:36, marginBottom:8 }}>📊</div>
                  <p style={{ color:C.gris }}>Aún no hay diagnósticos para mostrar en el dashboard.</p>
                </div>
              ) : (
                <>
                  {/* Controles: filtro + exportar */}
                  <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:16,gap:12}}>
                    <div style={{display:"flex",alignItems:"center",gap:10}}>
                      <span style={{fontSize:12,color:C.gris,fontWeight:600}}>Filtrar:</span>
                      <select value={filtroEmpresa} onChange={e=>setFiltroEmpresa(e.target.value)}
                        style={{padding:"7px 12px",border:`1px solid ${C.borde}`,borderRadius:8,background:C.blanco,color:C.oscuro,fontSize:12,cursor:"pointer",outline:"none"}}>
                        <option value="todas">Todas las empresas ({todasEmpresas.length})</option>
                        {todasEmpresas.map(e=><option key={e} value={e}>{e}</option>)}
                      </select>
                      {filtroEmpresa!=="todas" && <button onClick={()=>setFiltroEmpresa("todas")} style={{padding:"6px 10px",border:"none",borderRadius:6,background:`${C.azul}15`,color:C.azul,fontSize:12,cursor:"pointer",fontWeight:600}}>✕ Quitar filtro</button>}
                    </div>
                    <button onClick={exportarDashboard}
                      style={{padding:"9px 18px",background:`linear-gradient(135deg,${pColor},${C.headerBg})`,border:"none",borderRadius:9,color:"#fff",fontSize:13,fontWeight:700,cursor:"pointer",display:"flex",alignItems:"center",gap:7}}>
                      ⬇ Exportar Dashboard PDF
                    </button>
                  </div>

                  {/* KPIs fila superior */}
                  <div style={{ display:"grid", gridTemplateColumns:"1.7fr repeat(5,1fr)", gap:10, marginBottom:20 }}>
                    {/* Tarjeta de cobertura vs. meta del programa */}
                    <div
                      onMouseEnter={e=>setTooltip({x:e.clientX,y:e.clientY,text:metaProveedores>0?`Meta del programa: ${metaProveedores} proveedores`:"Define la meta de proveedores editando el programa"})}
                      onMouseLeave={()=>setTooltip(null)}
                      style={{ background:C.blanco, border:`1px solid ${pColor}33`, borderRadius:10, padding:"12px 14px", cursor:"default", transition:"transform 0.15s,box-shadow 0.15s" }}
                      onMouseOver={e=>{e.currentTarget.style.transform="translateY(-2px)";e.currentTarget.style.boxShadow=`0 4px 16px ${pColor}22`;}}
                      onMouseOut={e=>{e.currentTarget.style.transform="";e.currentTarget.style.boxShadow="";setTooltip(null);}}>
                      <div style={{ fontSize:9, color:C.gris, textTransform:"uppercase", letterSpacing:0.5, marginBottom:4 }}>Cobertura del Programa</div>
                      {metaProveedores>0 ? (
                        <>
                          <div style={{ display:"flex", alignItems:"baseline", gap:6, marginBottom:6 }}>
                            <span style={{ fontSize:22, fontWeight:800, color:pColor, lineHeight:1 }}>{totalRegistrados}</span>
                            <span style={{ fontSize:13, fontWeight:600, color:C.grisCl }}>/ {metaProveedores}</span>
                            <span style={{ fontSize:12, fontWeight:700, color:pColor, marginLeft:"auto" }}>{pctCobertura}%</span>
                          </div>
                          <div style={{ height:6, background:C.fondo, borderRadius:3, overflow:"hidden", marginBottom:8 }}>
                            <div style={{ width:`${Math.min(pctCobertura,100)}%`, height:"100%", background:pColor, borderRadius:3, transition:"width 0.4s" }}/>
                          </div>
                          <div style={{ display:"flex", gap:10 }}>
                            <div style={{ flex:1 }}>
                              <div style={{ fontSize:13, fontWeight:800, color:"#E8A020" }}>{pendientesDiag.length}</div>
                              <div style={{ fontSize:8, color:C.gris, lineHeight:1.3 }}>Registrados<br/>sin completar</div>
                            </div>
                            <div style={{ flex:1 }}>
                              <div style={{ fontSize:13, fontWeight:800, color:C.grisCl }}>{porRegistrar}</div>
                              <div style={{ fontSize:8, color:C.gris, lineHeight:1.3 }}>Por sumar<br/>al sistema</div>
                            </div>
                          </div>
                        </>
                      ) : (
                        <>
                          <div style={{ fontSize:22, fontWeight:800, color:pColor, lineHeight:1, marginBottom:6 }}>{totalRegistrados}</div>
                          <div style={{ fontSize:10, color:C.grisCl }}>Define la meta de proveedores editando el programa para ver el % de cobertura.</div>
                        </>
                      )}
                    </div>

                    {[
                      {l:"Puntaje promedio", v:pgPromedio!==null?`${fmtPunt(pgPromedio,2)}`:"—", c:pgPromedio!==null?getNivel(pgPromedio).color:C.gris, tip:"Promedio general de madurez"},
                      {l:"Nivel promedio", v:nivelPromedio?.label||"—", c:nivelPromedio?.color||C.gris, tip:"Nivel de madurez promedio del programa"},
                      {l:"Con comparativo", v:provsConAmbos.length, c:"#9B59B6", tip:"Empresas con diagnóstico inicial y final"},
                      {l:"Mejor dimensión", v:mejorDim?mejorDim.dim.nombre:"—", c:C.verde, small:true, tip:mejorDim?`Puntaje promedio: ${fmtPunt(mejorDim.prom)}`:""},
                      {l:"A reforzar", v:peorDim?peorDim.dim.nombre:"—", c:"#E74C3C", small:true, tip:peorDim?`Puntaje promedio: ${fmtPunt(peorDim.prom)}`:""},
                    ].map(s=>(
                      <div key={s.l}
                        onMouseEnter={e=>setTooltip({x:e.clientX,y:e.clientY,text:s.tip})}
                        onMouseLeave={()=>setTooltip(null)}
                        style={{ background:C.blanco, border:`1px solid ${s.c}33`, borderRadius:10, padding:"12px 10px", textAlign:"center", cursor:"default", transition:"transform 0.15s,box-shadow 0.15s" }}
                        onMouseOver={e=>{e.currentTarget.style.transform="translateY(-2px)";e.currentTarget.style.boxShadow=`0 4px 16px ${s.c}22`;}}
                        onMouseOut={e=>{e.currentTarget.style.transform="";e.currentTarget.style.boxShadow="";setTooltip(null);}}>
                        <div style={{ fontSize:9, color:C.gris, textTransform:"uppercase", letterSpacing:0.5, marginBottom:4 }}>{s.l}</div>
                        <div style={{ fontSize:s.small?12:22, fontWeight:800, color:s.c, lineHeight:1.2 }}>{s.v}</div>
                      </div>
                    ))}
                  </div>

                  {/* Fila principal: gráficos izquierda + tabla derecha */}
                  <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:16, marginBottom:16 }}>

                    {/* Izquierda */}
                    <div style={{ display:"flex", flexDirection:"column", gap:14 }}>
                      {/* Radar promedio */}
                      <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:14, padding:20 }}>
                        <div style={{ fontSize:12, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:4 }}>RADAR PROMEDIO DEL PROGRAMA</div>
                        <div style={{ fontSize:11, color:C.grisCl, marginBottom:12 }}>Promedio de todos los proveedores evaluados</div>
                        <RadarChart dims={dims} series={[{
                          data: (() => {
                            const obj = {};
                            dims.forEach(d => {
                              const vals = ds.filter(x=>x.tipo==="entrada").map(x=>pdim(d,x.datosEntrada||{})).filter(v=>v!==null);
                              if(vals.length) { d.preguntas.forEach(p => { obj[p.id] = vals.reduce((a,b)=>a+b,0)/vals.length; }); }
                            });
                            return obj;
                          })(),
                          color: pColor, label:"Promedio"
                        }]} size={220}/>
                      </div>

                      {/* Promedio por dimensión */}
                      <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:14, padding:20 }}>
                        <div style={{ fontSize:12, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:14 }}>PROMEDIO POR DIMENSIÓN</div>
                        {dimPromedios.map(({dim,prom})=>{
                          const n=prom!==null?getNivel(prom):null; const pct=prom!==null?a5to100(prom):0;
                          return (
                            <div key={dim.id} style={{ marginBottom:10 }}
                              onMouseEnter={e=>setTooltip({x:e.clientX,y:e.clientY,text:`${dim.nombre}: ${fmtPunt(prom,2)} · ${n?.label||"Sin datos"}`})}
                              onMouseLeave={()=>setTooltip(null)}>
                              <div style={{ display:"flex", justifyContent:"space-between", marginBottom:3 }}>
                                <span style={{ fontSize:12, color:C.oscuro }}>{dim.nombre}</span>
                                <span style={{ fontSize:11, fontWeight:700, color:n?.color||C.gris }}>{fmtPunt(prom,2)} {n?`· ${n.label}`:""}</span>
                              </div>
                              <div style={{ height:8, background:C.fondo, borderRadius:4, overflow:"hidden" }}>
                                <div style={{ width:`${pct}%`, height:"100%", background:n?.color||pColor, borderRadius:4, transition:"width 0.4s" }}/>
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    </div>

                    {/* Derecha */}
                    <div style={{ display:"flex", flexDirection:"column", gap:14 }}>
                      {/* Distribución de niveles */}
                      <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:14, padding:20 }}>
                        <div style={{ fontSize:12, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:14 }}>DISTRIBUCIÓN DE NIVELES</div>
                        {(() => {
                          const conteo = {}; NV_CFG.forEach(n => conteo[n.label] = 0);
                          entradasConPG.forEach(p => { const nv=getNivel(p.pg); conteo[nv.label]=(conteo[nv.label]||0)+1; });
                          const total = entradasConPG.length || 1;
                          return NV_CFG.map((nv,i) => {
                            const cnt = conteo[nv.label]||0;
                            const pct = Math.round((cnt/total)*100);
                            return cnt > 0 ? (
                              <div key={i} style={{ marginBottom:10 }}
                                onMouseEnter={e=>setTooltip({x:e.clientX,y:e.clientY,text:`${nv.label}: ${cnt} empresa${cnt!==1?"s":""} (${pct}%)`})}
                                onMouseLeave={()=>setTooltip(null)}>
                                <div style={{ display:"flex", justifyContent:"space-between", marginBottom:3 }}>
                                  <span style={{ fontSize:12, color:C.oscuro, fontWeight:600 }}>{nv.label}</span>
                                  <span style={{ fontSize:12, fontWeight:700, color:nv.color }}>{cnt} empresa{cnt!==1?"s":""} · {pct}%</span>
                                </div>
                                <div style={{ height:12, background:C.fondo, borderRadius:6, overflow:"hidden" }}>
                                  <div style={{ width:`${pct}%`, height:"100%", background:nv.color, borderRadius:6, transition:"width 0.5s" }}/>
                                </div>
                              </div>
                            ) : null;
                          });
                        })()}
                      </div>

                      {/* Contadores */}
                      <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:12 }}>
                        <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:12, padding:16 }}>
                          <div style={{ fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:10 }}>POR CONSULTOR</div>
                          {(()=>{ const m={}; (programa.diagnosticos||[]).forEach(d=>{const c=d.infoGeneral?.consultor||"Sin asignar";m[c]=(m[c]||0)+1;}); return Object.entries(m).sort((a,b)=>b[1]-a[1]).map(([k,v],i)=>(
                            <div key={i} style={{ display:"flex", justifyContent:"space-between", padding:"5px 0", borderBottom:`1px solid ${C.borde}`, fontSize:12 }}>
                              <span style={{ color:C.oscuro }}>👤 {k}</span>
                              <span style={{ fontWeight:800, color:pColor }}>{v}</span>
                            </div>
                          )); })()}
                        </div>
                        <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:12, padding:16 }}>
                          <div style={{ fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:10 }}>POR MODALIDAD</div>
                          {(()=>{ const m={}; (programa.diagnosticos||[]).forEach(d=>{const c=d.infoGeneral?.modalidad||"Sin definir";m[c]=(m[c]||0)+1;}); return Object.entries(m).sort((a,b)=>b[1]-a[1]).map(([k,v],i)=>(
                            <div key={i} style={{ display:"flex", justifyContent:"space-between", padding:"5px 0", borderBottom:`1px solid ${C.borde}`, fontSize:12 }}>
                              <span style={{ color:C.oscuro }}>{k}</span>
                              <span style={{ fontWeight:800, color:C.verde }}>{v}</span>
                            </div>
                          )); })()}
                        </div>
                      </div>
                    </div>
                  </div>

                </>
              )}

              {/* ══════════════════════════════════════════════════
                  MÓDULOS NUEVOS
              ══════════════════════════════════════════════════ */}
              {entradasConPG.length > 0 && (<>

                {/* ── 1. ALERTAS CRÍTICAS ── */}
                {(() => {
                  const alertas = [];
                  entradasConPG.forEach(p => {
                    // Dimensiones con puntaje < 30%
                    dims.forEach(d => {
                      const prom = pdim(d, p.dims?.find(x=>x.dim.id===d.id)?.dim ? {} : (() => {
                        const diag = ds.find(x=>x.tipo==="entrada"&&x.infoGeneral?.empresa===p.empresa);
                        return diag?.datosEntrada||{};
                      })());
                      if (prom !== null && a5to100(prom) < 30) {
                        alertas.push({ empresa: p.empresa, tipo: "dimension", detalle: `${d.nombre}: ${fmtPunt(prom)}`, color: "#E74C3C" });
                      }
                    });
                    // Diagnóstico incompleto (tiene preguntas sin responder)
                    const diag = ds.find(x=>x.tipo==="entrada"&&x.infoGeneral?.empresa===p.empresa);
                    if (diag) {
                      const totalPreg = dims.reduce((a,d)=>a+d.preguntas.length,0);
                      const respondidas = Object.keys(diag.datosEntrada||{}).length;
                      if (respondidas < totalPreg) {
                        alertas.push({ empresa: p.empresa, tipo: "incompleto", detalle: `${respondidas}/${totalPreg} preguntas respondidas`, color: "#E8A020" });
                      }
                    }
                  });
                  if (!alertas.length) return null;
                  return (
                    <div style={{ background:C.blanco, border:`1px solid #E74C3C33`, borderRadius:14, padding:20, marginTop:16 }}>
                      <div style={{ fontSize:12, fontWeight:700, color:"#E74C3C", textTransform:"uppercase", letterSpacing:1, marginBottom:14 }}>🚨 ALERTAS CRÍTICAS</div>
                      <div style={{ display:"flex", flexDirection:"column", gap:8 }}>
                        {alertas.slice(0,15).map((a,i)=>(
                          <div key={i} style={{ display:"flex", alignItems:"center", gap:12, padding:"9px 12px", background:`${a.color}08`, border:`1px solid ${a.color}33`, borderRadius:8 }}>
                            <div style={{ width:8, height:8, borderRadius:"50%", background:a.color, flexShrink:0 }}/>
                            <span style={{ fontSize:12, fontWeight:700, color:C.oscuro }}>{a.empresa}</span>
                            <span style={{ fontSize:11, color:C.gris }}>·</span>
                            <span style={{ fontSize:11, color:a.color, fontWeight:600 }}>{a.tipo==="incompleto"?"⚠ Diagnóstico incompleto":a.tipo==="dimension"?"Puntaje crítico":""} — {a.detalle}</span>
                          </div>
                        ))}
                        {alertas.length>15 && <div style={{fontSize:11,color:C.gris,textAlign:"center"}}>...y {alertas.length-15} alertas más</div>}
                      </div>
                    </div>
                  );
                })()}

                {/* ── 3. DISTRIBUCIÓN DE NIVELES POR DIMENSIÓN (barras apiladas) ── */}
                <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:14, padding:20, marginTop:16 }}>
                  <div style={{ fontSize:12, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:14 }}>📊 DISTRIBUCIÓN DE NIVELES POR DIMENSIÓN</div>
                  {dims.map(d => {
                    const conteo = {}; NV_CFG.forEach(n=>conteo[n.label]=0);
                    entradasConPG.forEach(p => {
                      const diag = ds.find(x=>x.tipo==="entrada"&&x.infoGeneral?.empresa===p.empresa);
                      if (!diag) return;
                      const prom = pdim(d, diag.datosEntrada||{});
                      if (prom!==null) { const nv=getNivel(prom); conteo[nv.label]=(conteo[nv.label]||0)+1; }
                    });
                    const total = entradasConPG.length||1;
                    return (
                      <div key={d.id} style={{ marginBottom:12 }}>
                        <div style={{ display:"flex", justifyContent:"space-between", marginBottom:4 }}>
                          <span style={{ fontSize:12, fontWeight:600, color:C.oscuro }}>{d.nombre}</span>
                          <span style={{ fontSize:11, color:C.gris }}>{entradasConPG.length} prov.</span>
                        </div>
                        <div style={{ display:"flex", height:16, borderRadius:8, overflow:"hidden", gap:1 }}>
                          {NV_CFG.map((nv,i) => {
                            const cnt = conteo[nv.label]||0;
                            const pct = Math.round((cnt/total)*100);
                            if (!cnt) return null;
                            return (
                              <div key={i} title={`${nv.label}: ${cnt} (${pct}%)`}
                                style={{ width:`${pct}%`, background:nv.color, display:"flex", alignItems:"center", justifyContent:"center", transition:"width 0.4s" }}>
                                {pct>10 && <span style={{ fontSize:9, color:"#fff", fontWeight:700 }}>{pct}%</span>}
                              </div>
                            );
                          })}
                        </div>
                      </div>
                    );
                  })}
                  <div style={{ display:"flex", gap:12, marginTop:10, flexWrap:"wrap" }}>
                    {NV_CFG.map(n=><div key={n.label} style={{ display:"flex", alignItems:"center", gap:4 }}><div style={{ width:10, height:10, borderRadius:2, background:n.color }}/><span style={{ fontSize:10, color:C.gris }}>{n.label}</span></div>)}
                  </div>
                </div>

                {/* ── 4. CRUCE POR RUBRO (heatmap) — agrupado por categoría macro ── */}
                {(() => {
                  // TODO: verificar existencia de este campo en Supabase — rubro se deriva del texto libre vía normalizarRubro()
                  const rubros = [...new Set(entradasConPG.map(p=>{
                    const d=ds.find(x=>x.tipo==="entrada"&&x.infoGeneral?.empresa===p.empresa);
                    return normalizarRubro(d?.infoGeneral?.rubro);
                  }))];
                  if (rubros.length < 2) return null;
                  return (
                    <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:14, padding:20, marginTop:16, overflowX:"auto" }}>
                      <div style={{ fontSize:12, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:14 }}>🔥 CRUCE POR RUBRO Y DIMENSIÓN</div>
                      <table style={{ width:"100%", borderCollapse:"collapse", minWidth:600 }}>
                        <thead>
                          <tr>
                            <th style={{ padding:"8px 12px", textAlign:"left", fontSize:11, color:C.gris, fontWeight:700, borderBottom:`1px solid ${C.borde}` }}>Macrocategoría</th>
                            {dims.map(d=><th key={d.id} style={{ padding:"8px 8px", textAlign:"center", fontSize:10, color:C.gris, fontWeight:700, borderBottom:`1px solid ${C.borde}`, maxWidth:80 }}>{d.nombre}</th>)}
                            <th style={{ padding:"8px 8px", textAlign:"center", fontSize:10, color:C.gris, fontWeight:700, borderBottom:`1px solid ${C.borde}` }}>Prom.</th>
                          </tr>
                        </thead>
                        <tbody>
                          {rubros.map((rubro,ri)=>{
                            const provRubro = entradasConPG.filter(p=>{
                              const d=ds.find(x=>x.tipo==="entrada"&&x.infoGeneral?.empresa===p.empresa);
                              return normalizarRubro(d?.infoGeneral?.rubro)===rubro;
                            });
                            const promsRubro = dims.map(d=>{
                              const vals = provRubro.map(p=>{
                                const diag=ds.find(x=>x.tipo==="entrada"&&x.infoGeneral?.empresa===p.empresa);
                                return pdim(d,diag?.datosEntrada||{});
                              }).filter(v=>v!==null);
                              return vals.length ? vals.reduce((a,b)=>a+b,0)/vals.length : null;
                            });
                            const promGral = promsRubro.filter(v=>v!==null).reduce((a,b)=>a+b,0)/(promsRubro.filter(v=>v!==null).length||1);
                            return (
                              <tr key={ri} style={{ borderBottom:`1px solid ${C.borde}` }}>
                                <td style={{ padding:"10px 12px", fontSize:12, fontWeight:600, color:C.oscuro }}>
                                  {rubro}
                                  <div style={{ fontSize:10, color:C.gris, fontWeight:400 }}>{provRubro.length} prov.</div>
                                </td>
                                {promsRubro.map((prom,di)=>{
                                  const n=prom!==null?getNivel(prom):null;
                                  const pct=prom!==null?a5to100(prom):null;
                                  return <td key={di} style={{ padding:"10px 8px", textAlign:"center" }}>
                                    {n ? <div style={{ background:`${n.color}22`, borderRadius:6, padding:"4px 0" }}>
                                      <div style={{ fontSize:12, fontWeight:800, color:n.color }}>{fmtPunt(prom,2)}</div>
                                      <div style={{ fontSize:8, color:n.color }}>{n.label}</div>
                                    </div> : <span style={{ color:C.grisCl }}>—</span>}
                                  </td>;
                                })}
                                {(() => { const n=getNivel(promGral); const pct=a5to100(promGral);
                                  return <td style={{ padding:"10px 8px", textAlign:"center" }}>
                                    <div style={{ fontSize:13, fontWeight:800, color:n.color }}>{fmtPunt(promGral,2)}</div>
                                  </td>;
                                })()}
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  );
                })()}

                {/* ── 5. DISTRIBUCIÓN GEOGRÁFICA ── */}
                {(() => {
                  const regMap = {};
                  entradasConPG.forEach(p => {
                    const diag = ds.find(x=>x.tipo==="entrada"&&x.infoGeneral?.empresa===p.empresa);
                    const region = diag?.infoGeneral?.region||"Sin región";
                    const pais = diag?.infoGeneral?.pais||"Chile";
                    if (!regMap[region]) regMap[region] = { count:0, pgs:[], rubros:{}, paises:{} };
                    regMap[region].count++;
                    regMap[region].pgs.push(p.pg);
                    regMap[region].paises[pais] = (regMap[region].paises[pais]||0)+1;
                    // Rubro macro normalizado — ver normalizarRubro()
                    const rubroMacro = normalizarRubro(diag?.infoGeneral?.rubro);
                    regMap[region].rubros[rubroMacro] = (regMap[region].rubros[rubroMacro]||0)+1;
                  });
                  const regiones = Object.entries(regMap).map(([nombre,v])=>({
                    nombre,
                    pais: Object.entries(v.paises).sort((a,b)=>b[1]-a[1])[0]?.[0]||"Chile",
                    count: v.count,
                    prom: v.pgs.reduce((a,b)=>a+b,0)/v.pgs.length,
                    rubroPred: Object.entries(v.rubros).sort((a,b)=>b[1]-a[1])[0]?.[0]||"—"
                  })).sort((a,b)=>b.count-a.count);
                  const maxCount = Math.max(...regiones.map(r=>r.count),1);
                  if (regiones.length < 2) return null;
                  return (
                    <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:14, padding:20, marginTop:16 }}>
                      <div style={{ fontSize:12, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:14 }}>🌎 DISTRIBUCIÓN GEOGRÁFICA</div>
                      <MapaLeaflet regiones={regiones} getNivel={getNivel} a5to100={a5to100}/>
                      <div style={{ marginTop:16, borderTop:`1px solid ${C.borde}`, paddingTop:14 }}>
                        <div style={{ fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:10 }}>DETALLE POR REGIÓN</div>
                        {regiones.map((r,i)=>{
                          const n=getNivel(r.prom); const pct=a5to100(r.prom); const barW=Math.round((r.count/maxCount)*100);
                          return (
                            <div key={i} style={{ marginBottom:12 }}>
                              <div style={{ display:"flex", justifyContent:"space-between", marginBottom:3 }}>
                                <span style={{ fontSize:12, fontWeight:600, color:C.oscuro }}>{r.nombre}<span style={{fontWeight:400,color:C.gris}}> · {r.pais}</span></span>
                                <div style={{ display:"flex", gap:12, alignItems:"center" }}>
                                  <span style={{ fontSize:11, color:C.gris }}>{r.count} prov.</span>
                                  <span style={{ fontSize:11, fontWeight:700, color:n.color }}>{fmtPunt(r.prom,2)} prom.</span>
                                </div>
                              </div>
                              <div style={{ height:14, background:C.fondo, borderRadius:7, overflow:"hidden" }}>
                                <div style={{ width:`${barW}%`, height:"100%", background:n.color, borderRadius:7, opacity:0.85, transition:"width 0.4s" }}/>
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  );
                })()}

                {/* ── 6. PUNTAJES POR EMPRESA (todas las dimensiones) ── */}
                <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:14, overflow:"hidden", marginTop:16 }}>
                  <div style={{ padding:"12px 16px", background:C.fondo, display:"flex", alignItems:"baseline", gap:10, flexWrap:"wrap" }}>
                    <span style={{ fontSize:12, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1 }}>PUNTAJES POR EMPRESA</span>
                    <span style={{ fontSize:11, color:C.grisCl }}>Puntaje de cada dimensión por empresa · si ya tiene diagnóstico final, se muestra debajo con →</span>
                  </div>
                  <div style={{ overflowX:"auto" }}>
                    <table style={{ width:"100%", borderCollapse:"collapse", minWidth:200 + dims.length*92 + 200 }}>
                      <thead>
                        <tr style={{ background:`${pColor}08` }}>
                          <th style={{ padding:"8px 12px", textAlign:"left", fontSize:10, color:C.gris, fontWeight:700, textTransform:"uppercase", borderBottom:`1px solid ${C.borde}`, position:"sticky", left:0, background:C.fondo }}>Empresa</th>
                          {dims.map(dim=>(
                            <th key={dim.id} style={{ padding:"8px 6px", textAlign:"center", fontSize:10, color:C.gris, fontWeight:700, textTransform:"uppercase", borderBottom:`1px solid ${C.borde}`, lineHeight:1.2, minWidth:84 }}>{dim.nombre}</th>
                          ))}
                          <th style={{ padding:"8px 8px", textAlign:"center", fontSize:10, color:C.gris, fontWeight:700, textTransform:"uppercase", borderBottom:`1px solid ${C.borde}` }}>Puntaje general</th>
                          <th style={{ padding:"8px 8px", textAlign:"center", fontSize:10, color:C.gris, fontWeight:700, textTransform:"uppercase", borderBottom:`1px solid ${C.borde}` }}>Var.</th>
                          <th style={{ padding:"8px 8px", textAlign:"center", fontSize:10, color:C.gris, fontWeight:700, textTransform:"uppercase", borderBottom:`1px solid ${C.borde}` }}>Estado</th>
                        </tr>
                      </thead>
                      <tbody>
                        {[...entradasConPG].sort((a,b)=>a.empresa.localeCompare(b.empresa,"es",{sensitivity:"base",numeric:true})).map((p,i)=>{
                          const nv=getNivel(p.pg);
                          const pgF=p.pgS; const delta=pgF!==null?(pgF-p.pg):null;
                          return (
                            <tr key={i} style={{ borderBottom:`1px solid ${C.borde}` }}
                              onMouseEnter={e=>setTooltip({x:e.clientX,y:e.clientY,text:`${p.empresa} · Consultor: ${p.consultor}`})}
                              onMouseLeave={()=>setTooltip(null)}>
                              <td style={{ padding:"8px 12px", fontSize:12, color:C.oscuro, fontWeight:600, position:"sticky", left:0, background:C.blanco }}>{p.empresa}</td>
                              {p.dims.map(({dim,val},di)=>{
                                const nI = val!==null?getNivel(val):null;
                                const vF = p.dimsS ? p.dimsS[di]?.val : null;
                                const nF = vF!==null&&vF!==undefined?getNivel(vF):null;
                                return (
                                  <td key={dim.id} style={{ padding:"6px 6px", textAlign:"center" }}>
                                    <div style={{ fontSize:13, fontWeight:800, color:nI?nI.color:C.grisCl }}>{fmtPunt(val)}</div>
                                    {nF && <div style={{ fontSize:10.5, fontWeight:700, color:nF.color }}>→ {fmtPunt(vF)}</div>}
                                  </td>
                                );
                              })}
                              <td style={{ padding:"6px 8px", textAlign:"center" }}>
                                <div style={{ fontSize:13, fontWeight:800, color:nv.color }}>{fmtPunt(p.pg,2)}</div>
                                {pgF!==null && <div style={{ fontSize:10.5, fontWeight:700, color:getNivel(pgF).color }}>→ {fmtPunt(pgF,2)}</div>}
                              </td>
                              <td style={{ padding:"6px 8px", textAlign:"center", fontSize:12, fontWeight:700, color:delta!==null?(delta>=0?"#16A085":"#E74C3C"):C.grisCl }}>{delta!==null?fmtVar(delta):"—"}</td>
                              <td style={{ padding:"6px 8px", textAlign:"center" }}>
                                <span style={{ fontSize:9, fontWeight:700, padding:"2px 6px", borderRadius:4,
                                  background:p.estado==="Validado"?"#EAF7F2":p.estado==="Descartado"?"#FFF0F0":"#FFFBF0",
                                  color:p.estado==="Validado"?"#16A085":p.estado==="Descartado"?"#E74C3C":"#A07820"
                                }}>{p.estado==="Validado"?"🟢":p.estado==="Descartado"?"🔴":"🟡"} {p.estado||"Pendiente"}</span>
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </div>

              </>)}
            </div>
          );
        })()}

        {/* ── LISTA DIAGNÓSTICOS ── */}
        {vistaTab==="diagnosticos" && (() => {
          const ds = programa.diagnosticos||[];
          const empresasMap = {};
          ds.forEach(d => {
            const nombreReal = (d.infoGeneral?.empresa||"").trim();
            const key = nombreReal || d.id;
            if (!empresasMap[key]) empresasMap[key] = { nombre:key, sinNombre:!nombreReal, diags:[] };
            empresasMap[key].diags.push(d);
          });
          const empresas = Object.values(empresasMap).filter(e =>
            !filtro || e.nombre.toLowerCase().includes(filtro.toLowerCase())
          );
          const normalizarParaOrden = (s) => (s||"").toString().trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"");
          const fechaEmp = (emp) => {
            const d = mejorDiagnostico(emp.diags.filter(x=>x.tipo==="entrada")) || emp.diags[0];
            return d?.fechaGuardado ? new Date(d.fechaGuardado).getTime() : 0;
          };
          const puntajeEmp = (emp) => {
            const d = mejorDiagnostico(emp.diags.filter(x=>x.tipo==="entrada"));
            if (!d) return -1;
            const pg = pglobal(dims, d.datosEntrada||{});
            return pg===null ? -1 : pg;
          };
          const estadoEmp = (emp) => {
            const d = mejorDiagnostico(emp.diags.filter(x=>x.tipo==="entrada"));
            return d?.infoGeneral?.estado || "Pendiente revisión";
          };
          empresas.sort((a,b) => {
            if (a.sinNombre !== b.sinNombre) return a.sinNombre ? 1 : -1; // sin nombre siempre al final
            switch(ordenDiag) {
              case "az": return normalizarParaOrden(a.nombre).localeCompare(normalizarParaOrden(b.nombre),"es");
              case "za": return normalizarParaOrden(b.nombre).localeCompare(normalizarParaOrden(a.nombre),"es");
              case "antiguo": return fechaEmp(a)-fechaEmp(b);
              case "puntajeDesc": return puntajeEmp(b)-puntajeEmp(a);
              case "puntajeAsc": return puntajeEmp(a)-puntajeEmp(b);
              case "estado": return estadoEmp(a).localeCompare(estadoEmp(b),"es");
              case "reciente": default: return fechaEmp(b)-fechaEmp(a);
            }
          });
          return (
            <>
            <div style={{ display:"flex", gap:10, marginBottom:14 }}>
              <input value={filtro} onChange={e=>setFiltro(e.target.value)} placeholder="🔍 Buscar empresa…"
                style={{ flex:1, padding:"10px 16px", background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:8, color:C.oscuro, fontSize:13, outline:"none" }}/>
              <select value={ordenDiag} onChange={e=>setOrdenDiag(e.target.value)}
                style={{ padding:"10px 14px", background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:8, color:C.oscuro, fontSize:13, outline:"none", cursor:"pointer" }}>
                <option value="reciente">🕐 Más reciente primero</option>
                <option value="antiguo">🕐 Más antiguo primero</option>
                <option value="az">A → Z</option>
                <option value="za">Z → A</option>
                <option value="puntajeDesc">📊 Puntaje: mayor a menor</option>
                <option value="puntajeAsc">📊 Puntaje: menor a mayor</option>
                <option value="estado">🏷 Por estado</option>
              </select>
              {seleccionFichas.size>0 && (
                <div style={{ position:"relative" }}>
                  <button disabled={descargando} onClick={()=>setMenuDescargaMasivaAbierto(v=>!v)} style={{ padding:"10px 18px", background: descargando?"#C8CDD4":"linear-gradient(135deg,#9B59B6,#8E44AD)", border:"none", borderRadius:8, color:"#fff", fontSize:13, fontWeight:700, cursor:descargando?"wait":"pointer", whiteSpace:"nowrap" }}>
                    {descargando ? "Generando…" : `⬇ Descargar fichas seleccionadas (${seleccionFichas.size}) ▾`}
                  </button>
                  {menuDescargaMasivaAbierto && (
                    <div style={{ position:"absolute", top:"calc(100% + 6px)", left:0, background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:10, boxShadow:"0 8px 28px rgba(0,0,0,0.18)", minWidth:260, overflow:"hidden", zIndex:50 }}>
                      {[["mentoria","🎓 Ficha Mentoría"],["inicial","📋 Ficha Diagnóstico Inicial"],["final","📊 Ficha Diagnóstico Final"],["comparativo","📈 Ficha Comparativo Inicial vs. Final"]].map(([tipo,label])=>(
                        <button key={tipo} onClick={()=>{
                          setMenuDescargaMasivaAbierto(false);
                          const seleccionados = empresas.filter(emp => seleccionFichas.has(emp.nombre)).map(emp => ({
                            dInicial: mejorDiagnostico(emp.diags.filter(d=>d.tipo==="entrada")),
                            dFinal: mejorDiagnostico(emp.diags.filter(d=>d.tipo==="salida")),
                            nombre: emp.nombre,
                          }));
                          descargarFichasSeleccionadas(seleccionados, tipo);
                        }} style={{ display:"block", width:"100%", textAlign:"left", padding:"10px 14px", background:"transparent", border:"none", borderBottom:`1px solid ${C.borde}`, color:C.oscuro, fontSize:13, cursor:"pointer" }}>{label}</button>
                      ))}
                    </div>
                  )}
                </div>
              )}
              {!esExterno && <button onClick={onNuevoDiag} style={{ padding:"10px 20px", background:`linear-gradient(135deg,${C.verde},${C.azul})`, border:"none", borderRadius:8, color:"#fff", fontSize:13, fontWeight:700, cursor:"pointer", whiteSpace:"nowrap" }}>+ Nueva empresa</button>}
            </div>
            {empresas.length===0 ? (
              <div style={{ background:C.blanco, border:`2px dashed ${C.borde}`, borderRadius:14, padding:48, textAlign:"center" }}>
                <div style={{ fontSize:36, marginBottom:8 }}>📋</div>
                <p style={{ color:C.gris }}>Aún no hay empresas evaluadas. Crea una nueva.</p>
              </div>
            ) : (
              <div style={{ display:"flex", flexDirection:"column", gap:12 }}>
                {empresas.map((emp,ei) => {
                  const entradasEmpresa = emp.diags.filter(d=>d.tipo==="entrada");
                  const dInicial = mejorDiagnostico(entradasEmpresa);
                  const dFinal   = mejorDiagnostico(emp.diags.filter(d=>d.tipo==="salida"));
                  const tieneDuplicados = entradasEmpresa.length > 1;
                  const duplicadosVisibles = duplicadosAbiertos.has(emp.nombre);
                  const pgI = dInicial?pglobal(dims, dInicial.datosEntrada||{}):null;
                  const pgF = dFinal?pglobal(dims, Object.keys(dFinal.datosSalida||{}).length>0 ? dFinal.datosSalida : (dFinal.datosEntrada||{})):null;
                  const nvI = pgI!==null?getNivel(pgI):null;
                  const nvF = pgF!==null?getNivel(pgF):null;
                  const tieneAmbos = !!(dInicial && dFinal);
                  const info = dInicial?.infoGeneral || emp.diags[0]?.infoGeneral || {};
                  return (
                    <div key={ei} style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:14, overflow:"hidden", boxShadow:"0 1px 6px rgba(0,0,0,0.05)" }}>
                      {/* Header empresa */}
                      <div style={{ padding:"14px 18px", display:"flex", alignItems:"center", justifyContent:"space-between", borderBottom:`1px solid ${C.borde}`, background:`${pColor}06` }}>
                        <div style={{ display:"flex", alignItems:"center", gap:12 }}>
                          {dInicial && (
                            <input type="checkbox" checked={seleccionFichas.has(emp.nombre)}
                              onChange={()=>setSeleccionFichas(prev=>{ const s=new Set(prev); s.has(emp.nombre)?s.delete(emp.nombre):s.add(emp.nombre); return s; })}
                              title="Seleccionar para descarga múltiple"
                              style={{ width:16, height:16, cursor:"pointer", accentColor:pColor, flexShrink:0 }}/>
                          )}
                          <div>
                            <div style={{ display:"flex", alignItems:"center", gap:10 }}>
                            {(() => { const logoE = emp.diags[0]?.infoGeneral?.logoEmpresa; return logoE ? <img src={logoE} alt="" style={{ height:32, objectFit:"contain", background:C.fondo, borderRadius:6, padding:"2px 6px", border:`1px solid ${C.borde}` }}/> : null; })()}
                            <div style={{ fontSize:15, fontWeight:800, color:C.oscuro }}>{emp.nombre}</div>
                          </div>
                            <div style={{ fontSize:12, color:C.gris, marginTop:2 }}>
                              {info.respondente&&`${info.respondente}`}{info.cargo&&` · ${info.cargo}`}
                              {info.consultor&&<span style={{marginLeft:6}}>👤 {info.consultor}</span>}
                              {info.modalidad&&<span style={{marginLeft:6, color:C.grisCl}}>· {info.modalidad}</span>}
                            </div>
                          </div>
                        </div>
                        <div style={{ display:"flex", alignItems:"center", gap:8 }}>
                          {tieneAmbos && !dFinal?._borrador && <span style={{ fontSize:11, fontWeight:700, color:C.verde, background:`${C.verde}15`, padding:"4px 10px", borderRadius:6 }}>✓ Inicial y Final guardados</span>}
                          {dInicial?._borrador && <span style={{ fontSize:11, fontWeight:700, color:"#E8A020", background:"#E8A02015", padding:"4px 10px", borderRadius:6 }}>📝 Borrador — pendiente guardar</span>}
                          {!dFinal && dInicial && !dInicial._borrador && <span style={{ fontSize:11, fontWeight:700, color:C.azul, background:`${C.azul}15`, padding:"4px 10px", borderRadius:6 }}>✓ Diagnóstico inicial guardado</span>}
                          {tieneDuplicados && (
                            <button onClick={()=>setDuplicadosAbiertos(prev=>{const s=new Set(prev); s.has(emp.nombre)?s.delete(emp.nombre):s.add(emp.nombre); return s;})}
                              style={{ fontSize:10, fontWeight:700, padding:"3px 8px", borderRadius:4, background:"#FFF0F0", color:"#E74C3C", border:"1px solid #E74C3C55", cursor:"pointer" }}>
                              ⚠ {entradasEmpresa.length} diagnósticos duplicados {duplicadosVisibles?"▲":"▼"}
                            </button>
                          )}
                          {dInicial && (
                            <div style={{ position:"relative" }}>
                              <button title="Descargar ficha…" disabled={descargando}
                                onClick={()=>setMenuDescargaAbierto(prev=>prev===emp.nombre?null:emp.nombre)}
                                style={{ padding:"6px 9px", background:`${pColor}12`, border:`1px solid ${pColor}33`, borderRadius:7, color:pColor, fontSize:14, cursor:descargando?"wait":"pointer", display:"flex", alignItems:"center", gap:4 }}>
                                ⬇ <span style={{ fontSize:10 }}>▾</span>
                              </button>
                              {menuDescargaAbierto===emp.nombre && (
                                <div style={{ position:"absolute", top:"calc(100% + 6px)", right:0, background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:10, boxShadow:"0 8px 28px rgba(0,0,0,0.18)", minWidth:240, overflow:"hidden", zIndex:50 }}>
                                  <button onClick={()=>descargarFichaTipo("mentoria", dInicial, dFinal, emp.nombre)} style={{ display:"block", width:"100%", textAlign:"left", padding:"10px 14px", background:"transparent", border:"none", borderBottom:`1px solid ${C.borde}`, color:C.oscuro, fontSize:13, cursor:"pointer" }}>🎓 Ficha Mentoría</button>
                                  <button onClick={()=>descargarFichaTipo("inicial", dInicial, dFinal, emp.nombre)} style={{ display:"block", width:"100%", textAlign:"left", padding:"10px 14px", background:"transparent", border:"none", borderBottom:`1px solid ${C.borde}`, color:C.oscuro, fontSize:13, cursor:"pointer" }}>📋 Ficha Diagnóstico Inicial</button>
                                  {dFinal && <button onClick={()=>descargarFichaTipo("final", dInicial, dFinal, emp.nombre)} style={{ display:"block", width:"100%", textAlign:"left", padding:"10px 14px", background:"transparent", border:"none", borderBottom:tieneAmbos?`1px solid ${C.borde}`:"none", color:C.oscuro, fontSize:13, cursor:"pointer" }}>📊 Ficha Diagnóstico Final</button>}
                                  {tieneAmbos && <button onClick={()=>descargarFichaTipo("comparativo", dInicial, dFinal, emp.nombre)} style={{ display:"block", width:"100%", textAlign:"left", padding:"10px 14px", background:"transparent", border:"none", color:C.oscuro, fontSize:13, cursor:"pointer" }}>📈 Ficha Comparativo Inicial vs. Final</button>}
                                </div>
                              )}
                            </div>
                          )}
                        </div>
                      </div>
                      {/* Panel de diagnósticos duplicados */}
                      {tieneDuplicados && duplicadosVisibles && (
                        <div style={{ padding:"14px 18px", background:"#FFF8F8", borderBottom:`1px solid ${C.borde}` }}>
                          <div style={{ fontSize:11, fontWeight:700, color:"#E74C3C", marginBottom:10, textTransform:"uppercase", letterSpacing:0.5 }}>
                            Todos los diagnósticos "entrada" de {emp.nombre} — revisa cuál conservar
                          </div>
                          <div style={{ display:"flex", flexDirection:"column", gap:8 }}>
                            {entradasEmpresa.map((d,di) => {
                              const respondidas = Object.keys(d.datosEntrada||{}).length;
                              const fecha = d.fechaGuardado ? new Date(d.fechaGuardado).toLocaleDateString("es-CL",{day:"2-digit",month:"long",year:"numeric",hour:"2-digit",minute:"2-digit"}) : "—";
                              return (
                                <div key={d.id} style={{ display:"flex", alignItems:"center", gap:10, padding:"9px 12px", background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:8 }}>
                                  <div style={{ width:24, height:24, borderRadius:"50%", background:"#FFF0F0", color:"#E74C3C", fontSize:11, fontWeight:800, display:"flex", alignItems:"center", justifyContent:"center", flexShrink:0 }}>{di+1}</div>
                                  <div style={{ flex:1, minWidth:0 }}>
                                    <div style={{ fontSize:12, color:C.oscuro, fontWeight:600 }}>Guardado {fecha}</div>
                                    <div style={{ fontSize:11, color:C.gris }}>
                                      {d.infoGeneral?.respondente||"—"}{d.infoGeneral?.cargo?` · ${d.infoGeneral.cargo}`:""} · {respondidas}/{dims.reduce((a,dm)=>a+dm.preguntas.length,0)} preguntas{d._borrador?" · 📝 borrador":""}
                                    </div>
                                  </div>
                                  {!esExterno && <>
                                    <button onClick={()=>onAbrirDiag(d)} style={{ padding:"6px 10px", background:`${C.azul}12`, border:`1px solid ${C.azul}33`, borderRadius:6, color:C.azul, fontSize:11, fontWeight:700, cursor:"pointer" }}>Ver</button>
                                    <button onClick={()=>{ if(window.confirm(`¿Eliminar este diagnóstico de ${emp.nombre}? Se moverá a la papelera y podrás restaurarlo.`)) onEliminarDiag(d.id); }} style={{ padding:"6px 10px", background:"#fff5f5", border:"1px solid #fcc", borderRadius:6, color:"#E74C3C", fontSize:11, cursor:"pointer" }}>🗑 Eliminar</button>
                                  </>}
                                </div>
                              );
                            })}
                          </div>
                        </div>
                      )}
                      {/* Columnas inicial / final */}
                      <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr" }}>
                        <div style={{ padding:"16px 18px", borderRight:`1px solid ${C.borde}` }}>
                          <div style={{ fontSize:10, fontWeight:700, color:dInicial?C.azul:C.grisCl, textTransform:"uppercase", letterSpacing:1, marginBottom:10 }}>📋 DIAGNÓSTICO INICIAL</div>
                          {dInicial ? (
                            <div>
                              <div style={{ fontSize:28, fontWeight:800, color:nvI?.color, lineHeight:1 }}>{fmtPunt(pgI,2)}</div>
                              <div style={{ fontSize:12, color:nvI?.color, fontWeight:700, marginBottom:6 }}>{nvI?.label}</div>
                              <div style={{ fontSize:11, color:C.gris, marginBottom:10 }}>{new Date(dInicial.fechaGuardado).toLocaleDateString("es-CL",{day:"2-digit",month:"short",year:"numeric"})}</div>
                              {/* Barras rápidas */}
                              {dims.map(dim=>{ const v=pdim(dim,dInicial.datosEntrada||{}); const pct=v!==null?a5to100(v):0; return <div key={dim.id} style={{marginBottom:4}}><div style={{display:"flex",justifyContent:"space-between",fontSize:9,color:C.gris,marginBottom:1}}><span>{dim.nombre}</span><span style={{fontWeight:700}}>{fmtPunt(v)}</span></div><div style={{height:3,background:C.fondo,borderRadius:2,overflow:"hidden"}}><div style={{width:`${pct}%`,height:"100%",background:pColor}}/></div></div>; })}
                              {!esExterno && <div style={{ display:"flex", gap:6, marginTop:10 }}>
                                <button onClick={()=>onAbrirDiag(dInicial)} style={{ flex:1, padding:"7px 10px", background:`${C.azul}12`, border:`1px solid ${C.azul}33`, borderRadius:7, color:C.azul, fontSize:12, fontWeight:700, cursor:"pointer" }}>Ver / Editar</button>
                                <button title="Eliminar diagnóstico inicial" onClick={()=>{ if(window.confirm("¿Eliminar el diagnóstico inicial? No se puede deshacer.")) onEliminarDiag(dInicial.id); }} style={{ padding:"7px 10px", background:"#fff5f5", border:"1px solid #fcc", borderRadius:7, color:"#E74C3C", fontSize:12, cursor:"pointer" }}>🗑</button>
                              </div>}
                            </div>
                          ) : (
                            <div>
                              <div style={{ color:C.grisCl, fontSize:13, fontStyle:"italic", marginBottom:10 }}>No completado</div>
                              {!esExterno && <button onClick={onNuevoDiag} style={{ padding:"7px 14px", background:`${C.azul}12`, border:`1px dashed ${C.azul}`, borderRadius:7, color:C.azul, fontSize:12, fontWeight:700, cursor:"pointer" }}>+ Agregar inicial</button>}
                            </div>
                          )}
                        </div>
                        <div style={{ padding:"16px 18px" }}>
                          <div style={{ fontSize:10, fontWeight:700, color:dFinal?C.verde:C.grisCl, textTransform:"uppercase", letterSpacing:1, marginBottom:10 }}>📊 DIAGNÓSTICO FINAL</div>
                          {dFinal ? (
                            <div>
                              <div style={{ fontSize:28, fontWeight:800, color:nvF?.color, lineHeight:1 }}>{fmtPunt(pgF,2)}</div>
                              <div style={{ fontSize:12, color:nvF?.color, fontWeight:700, marginBottom:6 }}>{nvF?.label}</div>
                              <div style={{ fontSize:11, color:C.gris, marginBottom:10 }}>{new Date(dFinal.fechaGuardado).toLocaleDateString("es-CL",{day:"2-digit",month:"short",year:"numeric"})}</div>
                              {dims.map(dim=>{ const v=pdim(dim, Object.keys(dFinal.datosSalida||{}).length>0 ? dFinal.datosSalida : (dFinal.datosEntrada||{})); const pct=v!==null?a5to100(v):0; return <div key={dim.id} style={{marginBottom:4}}><div style={{display:"flex",justifyContent:"space-between",fontSize:9,color:C.gris,marginBottom:1}}><span>{dim.nombre}</span><span style={{fontWeight:700}}>{fmtPunt(v)}</span></div><div style={{height:3,background:C.fondo,borderRadius:2,overflow:"hidden"}}><div style={{width:`${pct}%`,height:"100%",background:C.verde}}/></div></div>; })}
                              {!esExterno && <div style={{ display:"flex", gap:6, marginTop:10 }}>
                                <button onClick={()=>onAbrirDiag(dFinal)} style={{ flex:1, padding:"7px 10px", background:`${C.verde}12`, border:`1px solid ${C.verde}33`, borderRadius:7, color:C.verde, fontSize:12, fontWeight:700, cursor:"pointer" }}>Ver / Editar</button>
                                <button title="Eliminar diagnóstico final" onClick={()=>{ if(window.confirm("¿Eliminar el diagnóstico final? No se puede deshacer.")) onEliminarDiag(dFinal.id); }} style={{ padding:"7px 10px", background:"#fff5f5", border:"1px solid #fcc", borderRadius:7, color:"#E74C3C", fontSize:12, cursor:"pointer" }}>🗑</button>
                              </div>}
                            </div>
                          ) : dInicial ? (
                            <div>
                              <div style={{ color:C.grisCl, fontSize:13, fontStyle:"italic", marginBottom:6 }}>Pendiente al cierre del programa</div>
                              <p style={{ fontSize:11, color:C.grisCl, marginBottom:10 }}>Se completará cuando finalice el programa de acompañamiento.</p>
                              {!esExterno && <button onClick={()=>onAbrirDiag({...dInicial, id:dInicial.id+"_final_new", tipo:"salida_nueva", datosEntrada:{}, indicadoresEntrada:{}})} style={{ padding:"7px 14px", background:`${C.verde}12`, border:`1px dashed ${C.verde}`, borderRadius:7, color:C.verde, fontSize:12, fontWeight:700, cursor:"pointer" }}>+ Agregar diagnóstico final</button>}
                            </div>
                          ) : (
                            <div style={{ color:C.grisCl, fontSize:13, fontStyle:"italic" }}>Primero completa el diagnóstico inicial</div>
                          )}
                        </div>
                      </div>
                      {/* Footer */}
                      <div style={{ padding:"10px 18px", borderTop:`1px solid ${C.borde}`, display:"flex", justifyContent:"space-between", alignItems:"center", background:C.fondo }}>
                        {tieneAmbos && !esExterno ? (
                          <button onClick={()=>onAbrirDiag({...dInicial, _verComparativo:true, _dFinal:dFinal})} style={{ padding:"7px 16px", background:"#9B59B615", border:"1px solid #9B59B633", borderRadius:7, color:"#9B59B6", fontSize:12, fontWeight:700, cursor:"pointer" }}>📈 Ver informe comparativo</button>
                        ) : <div/>}
                        {!esExterno && <button onClick={()=>{ const pw=window.prompt(`Para eliminar "${emp.nombre}" escribe la contraseña:`); if(pw==="Cidere123") emp.diags.forEach(d=>onEliminarDiag(d.id)); else if(pw!==null) window.alert("Contraseña incorrecta."); }} style={{ padding:"7px 10px", background:"#fff5f5", border:"1px solid #fcc", borderRadius:7, color:"#E74C3C", fontSize:12, cursor:"pointer" }}>✕ Eliminar</button>}
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
            </>
          );
        })()}
      </div>
    </div>
  );
}

/* ═══════════════════════════════════════════
   MODAL GUARDAR DIAGNÓSTICO
═══════════════════════════════════════════ */
function ModalGuardar({ infoGeneral, tieneInicial, esActualizacion, onGuardar, onCerrar }) {
  const tipo = tieneInicial ? "salida" : "entrada";
  if (esActualizacion) {
    // Es un diagnóstico inicial ya guardado — ofrecer actualizar
    return (
      <Modal onClose={onCerrar} width={440}>
        <h2 style={{ fontSize:20, fontWeight:800, color:C.oscuro, margin:"0 0 4px 0" }}>Actualizar diagnóstico</h2>
        <p style={{ fontSize:13, color:C.gris, margin:"0 0 20px 0" }}>Proveedor: <strong style={{color:C.oscuro}}>{infoGeneral.empresa||"Sin nombre"}</strong></p>
        <div style={{ background:`${C.azul}10`, border:`2px solid ${C.azul}`, borderRadius:12, padding:18, marginBottom:16, textAlign:"center" }}>
          <div style={{ fontSize:22, marginBottom:6 }}>📋</div>
          <div style={{ fontSize:15, fontWeight:700, color:C.azul }}>Actualizar Diagnóstico Inicial</div>
          <div style={{ fontSize:12, color:C.gris, marginTop:4 }}>Se sobreescribirá el diagnóstico inicial con los datos actuales</div>
        </div>
        <p style={{ fontSize:12, color:"#A07820", background:"#FFF8EC", border:"1px solid #E8A020", borderRadius:8, padding:"10px 14px", marginBottom:16 }}>
          ⚠ Los cambios reemplazarán el diagnóstico inicial guardado anteriormente.
        </p>
        <div style={{ display:"flex", gap:10 }}>
          <button onClick={onCerrar} style={{ flex:1, padding:"11px", border:`1px solid ${C.borde}`, borderRadius:8, background:"transparent", color:C.gris, cursor:"pointer" }}>Cancelar</button>
          <button onClick={()=>onGuardar("entrada")} style={{ flex:2, padding:"11px", background:`linear-gradient(135deg,${C.azul},#1A5A9A)`, border:"none", borderRadius:8, color:"#fff", fontWeight:700, cursor:"pointer" }}>✓ Actualizar diagnóstico inicial</button>
        </div>
      </Modal>
    );
  }
  return (
    <Modal onClose={onCerrar} width={440}>
      <h2 style={{ fontSize:20, fontWeight:800, color:C.oscuro, margin:"0 0 4px 0" }}>Guardar diagnóstico</h2>
      <p style={{ fontSize:13, color:C.gris, margin:"0 0 20px 0" }}>Proveedor: <strong style={{color:C.oscuro}}>{infoGeneral.empresa||"Sin nombre"}</strong></p>
      <div style={{ background:tipo==="entrada"?`${C.azul}10`:`${C.verde}10`, border:`2px solid ${tipo==="entrada"?C.azul:C.verde}`, borderRadius:12, padding:18, marginBottom:20, textAlign:"center" }}>
        <div style={{ fontSize:22, marginBottom:6 }}>{tipo==="entrada"?"📋":"📊"}</div>
        <div style={{ fontSize:15, fontWeight:700, color:tipo==="entrada"?C.azul:C.verde }}>{tipo==="entrada"?"Diagnóstico Inicial":"Diagnóstico Final"}</div>
        <div style={{ fontSize:12, color:C.gris, marginTop:4 }}>{tipo==="entrada"?"Línea base — inicio del programa":"Línea de salida — cierre del programa"}</div>
      </div>
      {tieneInicial && <p style={{ fontSize:12, color:C.verde, marginBottom:16, textAlign:"center" }}>✓ Ya existe diagnóstico inicial. Este se guardará como diagnóstico final.</p>}
      <div style={{ display:"flex", gap:10 }}>
        <button onClick={onCerrar} style={{ flex:1, padding:"11px", border:`1px solid ${C.borde}`, borderRadius:8, background:"transparent", color:C.gris, cursor:"pointer" }}>Cancelar</button>
        <button onClick={()=>onGuardar(tipo)} style={{ flex:2, padding:"11px", background:`linear-gradient(135deg,${C.verde},${C.azul})`, border:"none", borderRadius:8, color:"#fff", fontWeight:700, cursor:"pointer" }}>Guardar {tipo==="entrada"?"diagnóstico inicial":"diagnóstico final"}</button>
      </div>
    </Modal>
  );
}

/* ═══════════════════════════════════════════
   EDITOR DE CONTENIDO (con contraseña)
═══════════════════════════════════════════ */
function EditorContenido({ dims, onSave, onClose, programaId }) {
  const PROGRAMA_ID = programaId;
  const [data, setData] = useState(JSON.parse(JSON.stringify(dims)));
  const [dimSel, setDimSel] = useState(0);
  const [pregSel, setPregSel] = useState(null);
  const [guardando, setGuardando] = useState(false);
  const [errorGuardado, setErrorGuardado] = useState("");
  const d = data[dimSel];
  const upd  = (di,f,v) => setData(p=>p.map((x,i)=>i!==di?x:{...x,[f]:v}));
  const updP = (di,pi,f,v) => setData(p=>p.map((x,i)=>i!==di?x:{...x,preguntas:x.preguntas.map((q,j)=>j!==pi?q:{...q,[f]:v})}));
  const updN = (di,pi,ni,v) => setData(p=>p.map((x,i)=>i!==di?x:{...x,preguntas:x.preguntas.map((q,j)=>j!==pi?q:{...q,niveles:(q.niveles||[]).map((n,k)=>k!==ni?n:v)})}));
  const addP = (di) => setData(p=>p.map((x,i)=>i!==di?x:{...x,preguntas:[...x.preguntas,{id:`${x.id}x${Date.now()}`,obligatoria:true,cuentaParaPuntaje:true,tipo:"escala_1_5",opciones:[],texto:"Nueva pregunta",criterio:"Criterio",evidencia:"",niveles:["Nivel 1","Nivel 2","Nivel 3","Nivel 4","Nivel 5"]}]}));
  const delP = (di,pi) => setData(p=>p.map((x,i)=>i!==di?x:{...x,preguntas:x.preguntas.filter((_,j)=>j!==pi)}));
  const addDim = () => {
    const nuevaDim = { _dimUuid:null, id:data.length+1, nombre:"Nueva dimensión", icono:"◆", acento:"#607D8B", objetivo:"", indicadorObjetivo:{label:"",tipo:"numero",placeholder:""}, preguntas:[] };
    setData(p => [...p, nuevaDim]);
    setDimSel(data.length);
    setPregSel(null);
  };
  const delDim = (di) => {
    setData(p => p.filter((_,i)=>i!==di));
    setDimSel(0);
    setPregSel(null);
  };
  const si = { padding:"9px 12px", background:C.fondo, border:`1px solid ${C.borde}`, borderRadius:7, color:C.oscuro, fontSize:13, outline:"none", width:"100%", boxSizing:"border-box", fontFamily:"inherit" };

  const handleGuardar = async () => {
    setErrorGuardado("");
    if (data.some(dd => dd.preguntas.length === 0)) {
      window.alert("Cada dimensión necesita al menos 1 pregunta. Agrega una pregunta o elimina la dimensión vacía antes de guardar.");
      return;
    }
    setGuardando(true);
    try {
      const { dimensiones: dimsAEliminar, preguntas: pregsAEliminar } = await sbCalcularCambiosDestructivos(PROGRAMA_ID, data);
      if (dimsAEliminar.length > 0 || pregsAEliminar.length > 0) {
        let msg = "";
        if (dimsAEliminar.length > 0) {
          msg += `Vas a eliminar ${dimsAEliminar.length} DIMENSIÓN(ES) COMPLETA(S), junto con todas sus preguntas:\n\n`;
          msg += dimsAEliminar.map(d => `• ${d.nombre}`).join("\n") + "\n\n";
        }
        if (pregsAEliminar.length > 0) {
          msg += `Vas a eliminar ${pregsAEliminar.length} pregunta(s) suelta(s) que ya existían:\n\n`;
          msg += pregsAEliminar.map(p => `• [${p.codigo}] ${p.texto}`).join("\n") + "\n\n";
        }
        msg += `Las respuestas ya guardadas en diagnósticos anteriores NO se borran de la base de datos, ` +
               `pero todo esto dejará de mostrarse y de contar en el puntaje de las próximas evaluaciones.\n\n` +
               `¿Confirmas que quieres continuar?`;
        const confirmado = window.confirm(msg);
        if (!confirmado) { setGuardando(false); return; }
      }
      const res = await sbGuardarContenidoDims(PROGRAMA_ID, data);
      if (res.ok) {
        await onSave(data);
      } else {
        setErrorGuardado(res.error || "Ocurrió un error al guardar. No se aplicó ningún cambio.");
      }
    } finally {
      setGuardando(false);
    }
  };

  return (
    <div style={{ position:"fixed", inset:0, background:"rgba(10,20,30,0.7)", zIndex:600, display:"flex", flexDirection:"column" }}>
      <div style={{ background:C.blanco, borderBottom:`1px solid ${C.borde}`, padding:"13px 24px", display:"flex", alignItems:"center", justifyContent:"space-between" }}>
        <div><div style={{ fontSize:11, color:C.gris, letterSpacing:1, textTransform:"uppercase" }}>Editor de Contenido</div><div style={{ fontSize:16, fontWeight:700, color:C.oscuro }}>Personaliza dimensiones y preguntas</div></div>
        <div style={{ display:"flex", alignItems:"center", gap:8 }}>
          {errorGuardado && <span style={{ fontSize:12, color:"#E74C3C", maxWidth:280 }}>{errorGuardado}</span>}
          <button onClick={onClose} disabled={guardando} style={{ padding:"9px 16px", borderRadius:8, border:`1px solid ${C.borde}`, background:"transparent", color:C.gris, cursor:guardando?"not-allowed":"pointer", fontSize:13 }}>Cancelar</button>
          <button onClick={handleGuardar} disabled={guardando} style={{ padding:"9px 18px", borderRadius:8, border:"none", background:guardando?C.grisCl:`linear-gradient(135deg,${C.verde},${C.azul})`, color:"#fff", fontWeight:700, cursor:guardando?"not-allowed":"pointer", fontSize:13 }}>{guardando?"Guardando...":"✓ Guardar cambios"}</button>
        </div>
      </div>
      <div style={{ display:"flex", flex:1, overflow:"hidden" }}>
        <div style={{ width:185, background:C.fondo, borderRight:`1px solid ${C.borde}`, overflowY:"auto" }}>

          {data.map((dd,di)=>(
            <div key={di} onClick={()=>{setDimSel(di);setPregSel(null);}} style={{ padding:"11px 16px", cursor:"pointer", borderLeft:`3px solid ${dimSel===di&&pregSel===null?dd.acento:"transparent"}`, background:dimSel===di&&pregSel===null?`${dd.acento}10`:"transparent" }}>
              <div style={{ fontSize:13 }}><span style={{ fontSize:11, fontWeight:600, color:dimSel===di?dd.acento:C.gris }}>{dd.nombre}</span></div>
              <div style={{ fontSize:10, color:C.grisCl, marginTop:2 }}>{dd.preguntas.length} preguntas</div>
            </div>
          ))}
          <div style={{ padding:"11px 16px" }}>
            <button onClick={addDim} style={{ width:"100%", padding:"9px", borderRadius:8, border:`1px dashed ${C.gris}`, background:"transparent", color:C.gris, fontSize:12, fontWeight:600, cursor:"pointer" }}>+ Agregar dimensión</button>
          </div>
        </div>
        <div style={{ flex:1, overflowY:"auto", padding:24, background:C.blanco }}>
          {data.length===0 ? (
            <div style={{ maxWidth:420, margin:"60px auto", textAlign:"center" }}>
              <div style={{ fontSize:36, marginBottom:12 }}>📋</div>
              <p style={{ fontSize:15, fontWeight:700, color:C.oscuro, marginBottom:8 }}>Este programa todavía no tiene ninguna dimensión</p>
              <p style={{ fontSize:13, color:C.gris, marginBottom:20 }}>Usa el botón "+ Agregar dimensión" en la barra lateral izquierda para crear la primera. Necesitas al menos una dimensión con una pregunta para poder guardar.</p>
            </div>
          ) : pregSel===null ? (
            <div style={{ maxWidth:660 }}>
              <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between", marginBottom:16 }}>
                <p style={{ fontSize:11, color:C.gris, textTransform:"uppercase", letterSpacing:1, margin:0 }}>Dimensión {d.id} — {d.nombre}</p>
                <button onClick={()=>{ if(window.confirm(`¿Eliminar la dimensión "${d.nombre}" y sus ${d.preguntas.length} pregunta(s)? Esto solo se aplica al guardar, todavía puedes cancelar después.`)) delDim(dimSel); }} style={{ padding:"6px 12px", borderRadius:6, border:"1px solid #fcc", background:"#fff5f5", color:"#E74C3C", fontSize:11, fontWeight:700, cursor:"pointer", whiteSpace:"nowrap" }}>🗑 Eliminar dimensión</button>
              </div>
              <div style={{ display:"grid", gridTemplateColumns:"2fr 1fr", gap:12, marginBottom:12 }}>
                <div><label style={{ display:"block", fontSize:11, color:C.gris, marginBottom:4, fontWeight:600 }}>NOMBRE</label><input value={d.nombre} onChange={e=>upd(dimSel,"nombre",e.target.value)} style={si}/></div>
                <div><label style={{ display:"block", fontSize:11, color:C.gris, marginBottom:4, fontWeight:600 }}>ICONO</label><input value={d.icono} onChange={e=>upd(dimSel,"icono",e.target.value)} style={{...si,fontSize:18}}/></div>
              </div>
              <div style={{ marginBottom:12 }}><label style={{ display:"block", fontSize:11, color:C.gris, marginBottom:4, fontWeight:600 }}>OBJETIVO</label><textarea value={d.objetivo} onChange={e=>upd(dimSel,"objetivo",e.target.value)} rows={3} style={{...si,resize:"vertical"}}/></div>
              <div style={{ marginBottom:24 }}><label style={{ display:"block", fontSize:11, color:C.gris, marginBottom:4, fontWeight:600 }}>INDICADOR OBJETIVO</label><input value={d.indicadorObjetivo?.label||""} onChange={e=>upd(dimSel,"indicadorObjetivo",{...d.indicadorObjetivo,label:e.target.value})} style={si}/></div>
              <p style={{ fontSize:11, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:10 }}>Preguntas</p>
              {d.preguntas.map((p,pi)=>(
                <div key={pi} style={{ background:C.fondo, border:`1px solid ${C.borde}`, borderRadius:10, padding:"12px 16px", marginBottom:8, display:"flex", alignItems:"flex-start", gap:10 }}>
                  <div style={{ flex:1 }}>
                    <span style={{ fontSize:10, fontWeight:700, color:p.obligatoria!==false?C.azul:C.grisCl }}>{p.obligatoria!==false?"● Obligatoria":"○ Opcional"}</span>
                    {p.cuentaParaPuntaje===false && <span style={{ fontSize:10, fontWeight:700, color:"#E67E22", marginLeft:8 }}>· No cuenta para el puntaje</span>}
                    <div style={{ fontSize:13, color:C.oscuro, marginTop:3 }}>{p.texto}</div>
                    <div style={{ fontSize:11, color:C.gris }}>{p.criterio}</div>
                  </div>
                  <div style={{ display:"flex", gap:6 }}>
                    <button onClick={()=>setPregSel({di:dimSel,pi})} style={{ padding:"6px 11px", borderRadius:6, border:`1px solid ${C.borde}`, background:C.blanco, color:C.gris, fontSize:12, cursor:"pointer" }}>Editar</button>
                    <button onClick={()=>delP(dimSel,pi)} style={{ padding:"6px 9px", borderRadius:6, border:"1px solid #fcc", background:"#fff5f5", color:"#E74C3C", fontSize:12, cursor:"pointer" }}>✕</button>
                  </div>
                </div>
              ))}
              <button onClick={()=>addP(dimSel)} style={{ width:"100%", marginTop:6, padding:"10px", borderRadius:8, border:`1px dashed ${d.acento}`, background:`${d.acento}08`, color:d.acento, fontSize:13, fontWeight:600, cursor:"pointer" }}>+ Agregar pregunta</button>
            </div>
          ) : (()=>{
            const {di,pi}=pregSel; const p=data[di].preguntas[pi];
            return (
              <div style={{ maxWidth:660 }}>
                <button onClick={()=>setPregSel(null)} style={{ marginBottom:16, padding:"7px 14px", borderRadius:6, border:`1px solid ${C.borde}`, background:"transparent", color:C.gris, fontSize:12, cursor:"pointer" }}>← Volver</button>
                <p style={{ fontSize:11, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:16 }}>Editar Pregunta {pi+1}</p>
                <div style={{ background:C.fondo, border:`1px solid ${C.borde}`, borderRadius:10, padding:"13px 16px", marginBottom:14, display:"flex", alignItems:"center", justifyContent:"space-between", flexWrap:"wrap", gap:10 }}>
                  <div><div style={{ fontSize:13, color:C.oscuro, fontWeight:600 }}>¿Pregunta obligatoria?</div><div style={{ fontSize:11, color:C.gris }}>Las obligatorias deben responderse para guardar</div></div>
                  <div style={{ display:"flex", gap:8 }}>
                    {[true,false].map(val=>(
                      <button key={String(val)} onClick={()=>updP(di,pi,"obligatoria",val)} style={{ padding:"7px 13px", borderRadius:7, border:`2px solid ${(p.obligatoria!==false)===val?(val?C.azul:C.grisCl):C.borde}`, background:(p.obligatoria!==false)===val?(val?`${C.azul}12`:"#F8F8FA"):"transparent", color:(p.obligatoria!==false)===val?(val?C.azul:C.gris):C.gris, fontSize:12, fontWeight:700, cursor:"pointer" }}>{val?"● Obligatoria":"○ Opcional"}</button>
                    ))}
                  </div>
                </div>
                <div style={{ background:C.fondo, border:`1px solid ${C.borde}`, borderRadius:10, padding:"13px 16px", marginBottom:14 }}>
                  <div style={{ fontSize:13, color:C.oscuro, fontWeight:600, marginBottom:8 }}>Tipo de pregunta</div>
                  <div style={{ display:"flex", gap:8, flexWrap:"wrap" }}>
                    {[{v:"escala_1_5",l:"Escala 1-5 (puntúa)"},{v:"opcion_multiple",l:"Opción múltiple (no puntúa)"}].map(op=>(
                      <button key={op.v} onClick={()=>{
                        updP(di,pi,"tipo",op.v);
                        if (op.v==="escala_1_5" && (!p.niveles || p.niveles.length===0)) updP(di,pi,"niveles",["Nivel 1","Nivel 2","Nivel 3","Nivel 4","Nivel 5"]);
                        if (op.v==="opcion_multiple") { updP(di,pi,"cuentaParaPuntaje",false); if (!p.opciones||p.opciones.length===0) updP(di,pi,"opciones",["Opción 1","Opción 2","Otra:"]); }
                      }} style={{ padding:"7px 13px", borderRadius:7, border:`2px solid ${(p.tipo||"escala_1_5")===op.v?C.azul:C.borde}`, background:(p.tipo||"escala_1_5")===op.v?`${C.azul}12`:"transparent", color:(p.tipo||"escala_1_5")===op.v?C.azul:C.gris, fontSize:12, fontWeight:700, cursor:"pointer" }}>{op.l}</button>
                    ))}
                  </div>
                </div>
                {(p.tipo||"escala_1_5")==="escala_1_5" ? (
                  <div style={{ background:C.fondo, border:`1px solid ${C.borde}`, borderRadius:10, padding:"13px 16px", marginBottom:14, display:"flex", alignItems:"center", justifyContent:"space-between", flexWrap:"wrap", gap:10 }}>
                    <div><div style={{ fontSize:13, color:C.oscuro, fontWeight:600 }}>¿Cuenta para el puntaje?</div><div style={{ fontSize:11, color:C.gris }}>Si eliges "No cuenta", la respuesta se guarda pero no se usa para calcular el % de la dimensión</div></div>
                    <div style={{ display:"flex", gap:8 }}>
                      {[true,false].map(val=>(
                        <button key={String(val)} onClick={()=>updP(di,pi,"cuentaParaPuntaje",val)} style={{ padding:"7px 13px", borderRadius:7, border:`2px solid ${(p.cuentaParaPuntaje!==false)===val?(val?C.verde:C.grisCl):C.borde}`, background:(p.cuentaParaPuntaje!==false)===val?(val?`${C.verde}12`:"#F8F8FA"):"transparent", color:(p.cuentaParaPuntaje!==false)===val?(val?C.verde:C.gris):C.gris, fontSize:12, fontWeight:700, cursor:"pointer" }}>{val?"● Cuenta para el puntaje":"○ No cuenta (solo informativa)"}</button>
                      ))}
                    </div>
                  </div>
                ) : (
                  <div style={{ background:"#FFF8EC", border:"1px solid #F0DBA0", borderRadius:10, padding:"11px 16px", marginBottom:14, fontSize:12, color:"#A07820" }}>Las preguntas de opción múltiple nunca cuentan para el puntaje — la respuesta queda guardada como información aparte.</div>
                )}
                <div style={{ marginBottom:12 }}><label style={{ display:"block", fontSize:11, color:C.gris, marginBottom:4, fontWeight:600 }}>TEXTO</label><textarea value={p.texto} onChange={e=>updP(di,pi,"texto",e.target.value)} rows={3} style={{...si,resize:"vertical"}}/></div>
                <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:12, marginBottom:12 }}>
                  <div><label style={{ display:"block", fontSize:11, color:C.gris, marginBottom:4, fontWeight:600 }}>CRITERIO</label><input value={p.criterio} onChange={e=>updP(di,pi,"criterio",e.target.value)} style={si}/></div>
                  <div><label style={{ display:"block", fontSize:11, color:C.gris, marginBottom:4, fontWeight:600 }}>ID <span style={{fontSize:10,color:C.grisCl,fontWeight:400}}>(no editable — protege los datos guardados)</span></label><input value={p.id} readOnly style={{...si, background:"#F0F0F0", color:C.grisCl, cursor:"not-allowed"}}/></div>
                </div>
                <div style={{ marginBottom:20 }}><label style={{ display:"block", fontSize:11, color:C.gris, marginBottom:4, fontWeight:600 }}>EJEMPLO EVIDENCIA</label><textarea value={p.evidencia} onChange={e=>updP(di,pi,"evidencia",e.target.value)} rows={2} style={{...si,resize:"vertical"}}/></div>

                {(p.tipo||"escala_1_5")==="escala_1_5" ? (
                  <>
                    <p style={{ fontSize:11, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:10 }}>Niveles de madurez (1 → 5)</p>
                    {(p.niveles||[]).map((nv,ni)=>(
                      <div key={ni} style={{ marginBottom:10 }}>
                        <div style={{ display:"flex", alignItems:"center", gap:8, marginBottom:4 }}>
                          <div style={{ width:22, height:22, borderRadius:"50%", background:NV_CFG[ni].color, display:"flex", alignItems:"center", justifyContent:"center", fontSize:11, fontWeight:700, color:"#fff" }}>{ni+1}</div>
                          <span style={{ fontSize:11, color:NV_CFG[ni].color, fontWeight:700, textTransform:"uppercase", letterSpacing:1 }}>{NV_CFG[ni].label}</span>
                        </div>
                        <textarea value={nv} onChange={e=>updN(di,pi,ni,e.target.value)} rows={2} style={{...si,resize:"vertical",borderColor:NV_CFG[ni].color+"44"}}/>
                      </div>
                    ))}
                  </>
                ) : (
                  <>
                    <p style={{ fontSize:11, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:10 }}>Alternativas (usa "Otra:" para que muestre un campo de texto libre)</p>
                    {(p.opciones||[]).map((op,oi)=>(
                      <div key={oi} style={{ display:"flex", gap:8, marginBottom:8, alignItems:"center" }}>
                        <input value={op} onChange={e=>updP(di,pi,"opciones",(p.opciones||[]).map((x,k)=>k!==oi?x:e.target.value))} style={si}/>
                        <button onClick={()=>updP(di,pi,"opciones",(p.opciones||[]).filter((_,k)=>k!==oi))} style={{ padding:"7px 10px", background:"#fff5f5", border:"1px solid #fcc", borderRadius:6, color:"#E74C3C", cursor:"pointer", fontSize:12 }}>✕</button>
                      </div>
                    ))}
                    <button onClick={()=>updP(di,pi,"opciones",[...(p.opciones||[]),"Nueva opción"])} style={{ padding:"7px 14px", borderRadius:7, border:`1px dashed ${C.gris}`, background:"transparent", color:C.gris, fontSize:12, fontWeight:600, cursor:"pointer" }}>+ Agregar alternativa</button>
                  </>
                )}
              </div>
            );
          })()}
        </div>
      </div>
    </div>
  );
}

/* ═══════════════════════════════════════════
   FICHA DE DIAGNÓSTICO (individual + comparativa)
═══════════════════════════════════════════ */
function FichaDiagnostico({ dims, infoGeneral, datosE, datosS, indE, indS, programa, modo, diagActual, onCerrar }) {
  const tieneE = Object.keys(datosE||{}).length>0;
  const tieneS = Object.keys(datosS||{}).length>0 || (modo==="salida" && Object.keys(datosE||{}).length>0);
  const esComparativa = tieneE && tieneS;
  const defaultTab = (modo==="salida" || !tieneE) ? (tieneS?"final":"inicial") : esComparativa ? "comparativo" : "inicial";
  const [tab, setTab] = useState(defaultTab);
  const [showMentorModal, setShowMentorModal] = useState(false);
  const [sintesisEditada, setSintesisEditada] = useState("");
  const [notaMentorEditada, setNotaMentorEditada] = useState("");

  const pgE = pglobal(dims, datosE||{});
  const pgS = tieneS ? pglobal(dims, Object.keys(datosS||{}).length>0 ? datosS : datosE) : null;
  const nivelE = pgE!==null ? getNivel(pgE) : null;
  const nivelS = pgS!==null ? getNivel(pgS) : null;
  const interpE = generarInterpretacion(dims, datosE||{});
  const interpS = tieneS ? generarInterpretacion(dims, datosS||{}) : null;
  const conclusion = esComparativa ? generarConclusion(dims, datosE, datosS, infoGeneral.empresa) : "";

  // datosActivos: usar datos del formulario, y si están vacíos, usar los del diagActual guardado
  const datosActivos = tab==="final"
    ? (Object.keys(datosS||{}).length>0 ? datosS : (diagActual?.datosSalida||datosE||{}))
    : (Object.keys(datosE||{}).length>0 ? datosE : (diagActual?.datosEntrada||{}));
  const indsActivos = tab==="final"
    ? (Object.keys(indS||{}).length>0 ? indS : (diagActual?.indicadoresSalida||indE||{}))
    : (Object.keys(indE||{}).length>0 ? indE : (diagActual?.indicadoresEntrada||{}));
  const dimRows = dims.map(d => ({
    d, pe: pdim(d, datosE||{}), ps: tieneS ? pdim(d, datosS||{}) : null,
    indE: indE?.[d.id], indS: indS?.[d.id],
  }));

  const fecha = new Date().toLocaleDateString("es-CL",{day:"2-digit",month:"long",year:"numeric"});

  return (
    <div style={{ position:"fixed", inset:0, background:"rgba(10,20,30,0.7)", zIndex:800, display:"flex", flexDirection:"column" }}>
      {/* Header modal */}
      <div style={{ background:C.headerBg, padding:"14px 28px", display:"flex", alignItems:"center", justifyContent:"space-between", flexShrink:0 }}>
        <div style={{ display:"flex", alignItems:"center", gap:14 }}>
          <span style={{ fontSize:22 }}>📄</span>
          <div>
            <div style={{ fontSize:10, color:"rgba(255,255,255,0.5)", letterSpacing:2, textTransform:"uppercase" }}>{programa?.nombre||"Programa"}</div>
            <div style={{ fontSize:16, fontWeight:800, color:"#fff" }}>Ficha de Diagnóstico Empresarial</div>
          </div>
        </div>
        <div style={{ display:"flex", gap:8 }}>
          <div style={{ display:"flex", gap:3, background:"rgba(255,255,255,0.08)", borderRadius:8, padding:3 }}>
              {tieneE && <button onClick={()=>setTab("inicial")} style={{ padding:"7px 14px", borderRadius:6, border:"none", cursor:"pointer", fontSize:12, fontWeight:700, background:tab==="inicial"?`linear-gradient(135deg,${C.azul},#1A5A9A)`:"transparent", color:tab==="inicial"?"#fff":"rgba(255,255,255,0.6)" }}>📋 Ficha Inicial</button>}
              {tieneS && <button onClick={()=>setTab("final")} style={{ padding:"7px 14px", borderRadius:6, border:"none", cursor:"pointer", fontSize:12, fontWeight:700, background:tab==="final"?`linear-gradient(135deg,${C.verde},#16A085)`:"transparent", color:tab==="final"?"#fff":"rgba(255,255,255,0.6)" }}>📊 Ficha Final</button>}
              {esComparativa && <button onClick={()=>setTab("comparativo")} style={{ padding:"7px 14px", borderRadius:6, border:"none", cursor:"pointer", fontSize:12, fontWeight:700, background:tab==="comparativo"?"linear-gradient(135deg,#9B59B6,#8E44AD)":"transparent", color:tab==="comparativo"?"#fff":"rgba(255,255,255,0.6)" }}>📈 Comparativo</button>}
              {!tieneE && !tieneS && <span style={{color:"rgba(255,255,255,0.5)",fontSize:12,padding:"7px 14px"}}>Sin datos disponibles</span>}
            </div>
          <button onClick={async()=>{
            try {
              const urlToB64 = async(url) => {
                if(!url || url.startsWith("data:")) return url;
                try { const r=await fetch(url); const b=await r.blob(); return new Promise(res=>{const fr=new FileReader();fr.onload=()=>res(fr.result);fr.readAsDataURL(b);}); } catch(_){ return url; }
              };
              const lp = await urlToB64(programa?.logoUrl);
              const le = await urlToB64(infoGeneral?.logoEmpresa);
              const html = tab==="comparativo"
                ? buildComparativoHTML(dims,{...infoGeneral,logoEmpresa:le},datosE,datosS,indE,indS,{...(programa||{}),logoUrl:lp})
                : buildFichaIndividualHTML(dims,{...infoGeneral,logoEmpresa:le},datosActivos,indsActivos,{...(programa||{}),logoUrl:lp},tab==="final");
              const tipoDoc = tab==="comparativo" ? "comparativo" : (tab==="final" ? "final" : "inicial");
              await descargarFichaPDF(html, { tipo:tipoDoc, empresa: infoGeneral?.empresa||"Sin_nombre", programaId: programa?.id, programaNombre: programa?.nombre, diagId: diagActual?.id });
            } catch(err) { alert("Error al exportar: " + err.message); }
          }} style={{ padding:"9px 18px", background:`linear-gradient(135deg,${C.verde},${C.azul})`, border:"none", borderRadius:8, color:"#fff", fontSize:13, fontWeight:700, cursor:"pointer" }}>⬇ Descargar PDF</button>
          {showMentorModal && (
            <div style={{position:"fixed",inset:0,background:"rgba(10,20,30,0.85)",zIndex:900,display:"flex",flexDirection:"column"}} onClick={()=>setShowMentorModal(false)}>
              {/* Toolbar */}
              <div style={{background:"#1A2E45",padding:"12px 20px",display:"flex",justifyContent:"space-between",alignItems:"center",flexShrink:0}} onClick={e=>e.stopPropagation()}>
                <div>
                  <div style={{fontSize:10,color:"#90C8F0",textTransform:"uppercase",letterSpacing:1}}>Ficha Mentoría — Vista previa editable</div>
                  <div style={{fontSize:12,color:"rgba(255,255,255,0.5)",marginTop:2}}>Haz clic en cualquier texto para editarlo directamente</div>
                </div>
                <div style={{display:"flex",gap:8}}>
                  <button onClick={()=>setShowMentorModal(false)} style={{padding:"8px 14px",background:"rgba(255,255,255,0.1)",border:"none",borderRadius:7,color:"#fff",cursor:"pointer",fontSize:13}}>✕ Cerrar</button>
                  <button onClick={async()=>{
                    const mentorArea = document.getElementById("mentor-preview-area");
                    if (!mentorArea) return;
                    // Capturar contenido editable actualizado
                    const urlToB64=async(url)=>{if(!url||url.startsWith("data:"))return url;try{const r=await fetch(url);const b=await r.blob();return new Promise(res=>{const fr=new FileReader();fr.onload=()=>res(fr.result);fr.readAsDataURL(b);});}catch(e){return url;}};
                    const lp=await urlToB64(programa?.logoUrl); const le=await urlToB64(infoGeneral?.logoEmpresa);
                    // Reemplazar src de logos en el innerHTML capturado
                    let contenido = mentorArea.innerHTML;
                    if(lp && programa?.logoUrl && !programa.logoUrl.startsWith("data:")) contenido = contenido.replaceAll(programa.logoUrl, lp);
                    if(le && infoGeneral?.logoEmpresa && !infoGeneral.logoEmpresa.startsWith("data:")) contenido = contenido.replaceAll(infoGeneral.logoEmpresa, le);
                    const css = "@page{size:A4 portrait;margin:10mm 12mm}*{box-sizing:border-box;-webkit-print-color-adjust:exact!important;print-color-adjust:exact!important;color-adjust:exact!important}html,body{width:210mm;font-family:'Segoe UI',Arial,sans-serif;color:#1C2B3A;font-size:10.5px;background:#fff}[contenteditable]{outline:none!important}";
                    const html = "<!DOCTYPE html><html lang='es'><head><meta charset='UTF-8'/><title>Ficha Mentoría</title><style>" + css + "</style></head><body style='padding:0;margin:0'>" + contenido + "</body></html>";
                    setShowMentorModal(false);
                    try {
                      await descargarFichaPDF(html, { tipo:"mentoria", empresa: infoGeneral?.empresa||"Sin_nombre", programaId: programa?.id, programaNombre: programa?.nombre, diagId: diagActual?.id });
                    } catch(err) { alert("Error al generar el PDF: " + err.message); }
                  }} style={{padding:"8px 18px",background:"linear-gradient(135deg,#9B59B6,#8E44AD)",border:"none",borderRadius:7,color:"#fff",fontWeight:700,cursor:"pointer",fontSize:13}}>⬇ Descargar PDF</button>
                </div>
              </div>
              {/* Vista previa scrollable */}
              <div style={{flex:1,overflowY:"auto",padding:"20px"}} onClick={e=>e.stopPropagation()}>
                <div id="mentor-preview-area" style={{maxWidth:"210mm",margin:"0 auto",background:"#fff",borderRadius:8,boxShadow:"0 4px 32px rgba(0,0,0,0.3)",padding:"11mm 13mm",minHeight:"297mm"}}
                  dangerouslySetInnerHTML={{__html: buildFichaMentorHTML(dims,infoGeneral,datosE,indE,programa,null,null,sintesisEditada.trim()||null,notaMentorEditada.trim()||null)
                    .replace(/<!DOCTYPE html>[\s\S]*?<body[^>]*>/i,"")
                    .replace(/<\/body>[\s\S]*?<\/html>/i,"")
                  }}
                />
              </div>
            </div>
          )}
          <button onClick={async()=>{
            const interp2=generarInterpretacion(dims,datosE||{});
            // Pre-llenar síntesis y nota del mentor
            setSintesisEditada(generarSintesisMentoria(dims, datosE||{}, capitalizarNombre(infoGeneral.empresa,{siglasLegales:true})));
            setNotaMentorEditada(infoGeneral.obsEnMentor ? (infoGeneral.notaMentor || infoGeneral.observaciones || "") : "");
            setShowMentorModal(true);
          }} style={{ padding:"9px 18px", background:"linear-gradient(135deg,#9B59B6,#8E44AD)", border:"none", borderRadius:8, color:"#fff", fontSize:13, fontWeight:700, cursor:"pointer" }}>📋 Ficha Mentor</button>
          <button onClick={onCerrar} style={{ padding:"9px 14px", background:"rgba(255,255,255,0.1)", border:"none", borderRadius:8, color:"#fff", fontSize:13, cursor:"pointer" }}>✕ Cerrar</button>
        </div>
      </div>

      {/* Contenido scrollable */}
      <div style={{ flex:1, overflowY:"auto", background:C.fondo, padding:"28px 0" }}>
        <div style={{ maxWidth:920, margin:"0 auto", padding:"0 24px" }}>

          {(tab==="inicial" || tab==="final") && (
            <>
              {/* Datos Generales */}
              <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:14, padding:24, marginBottom:18 }}>
                <div style={{ fontSize:11, color:C.gris, letterSpacing:2, textTransform:"uppercase", marginBottom:14 }}>Datos Generales</div>
                <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fit,minmax(180px,1fr))", gap:16 }}>
                  {[
                    ["Empresa", infoGeneral.empresa||"—"],
                    ["Representante", infoGeneral.respondente||"—"],
                    ["Cargo", infoGeneral.cargo||"—"],
                    ["Facturación total 2025", infoGeneral.facturacionTotal?`MM$ ${infoGeneral.facturacionTotal}`:"—"],
                    ["Fecha de aplicación", fecha],
                  ].map(([l,v])=>(
                    <div key={l}>
                      <div style={{ fontSize:10, color:C.grisCl, fontWeight:700, textTransform:"uppercase", letterSpacing:0.5, marginBottom:3 }}>{l}</div>
                      <div style={{ fontSize:14, color:C.oscuro, fontWeight:600 }}>{v}</div>
                    </div>
                  ))}
                </div>
              </div>

              {/* Resumen Ejecutivo */}
              {(() => {
                const pgActivo = tab==="final" ? pgS : pgE;
                const nivelActivo = pgActivo!==null ? getNivel(pgActivo) : null;
                const interpActivo = tab==="final" ? interpS : interpE;
                return (
                  <div style={{ background:`linear-gradient(135deg,${C.headerBg},${tab==="final"?C.verde:C.azul})`, borderRadius:14, padding:24, marginBottom:18, color:"#fff" }}>
                    <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between", marginBottom:12 }}>
                      <div style={{ fontSize:11, letterSpacing:2, textTransform:"uppercase", color:"rgba(255,255,255,0.6)" }}>
                        {tab==="final"?"📊 Diagnóstico Final — Línea de Salida":"📋 Diagnóstico Inicial — Línea Base"}
                      </div>
                    </div>
                    <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fit,minmax(160px,1fr))", gap:16 }}>
                      <div>
                        <div style={{ fontSize:10, color:"rgba(255,255,255,0.5)", textTransform:"uppercase", letterSpacing:1, marginBottom:4 }}>Puntaje General</div>
                        <div style={{ fontSize:36, fontWeight:800 }}>{pgActivo!==null?`${fmtPunt(pgActivo,2)}`:"—"}</div>
                      </div>
                      <div>
                        <div style={{ fontSize:10, color:"rgba(255,255,255,0.5)", textTransform:"uppercase", letterSpacing:1, marginBottom:4 }}>Nivel de Madurez</div>
                        <div style={{ fontSize:18, fontWeight:700, color:nivelActivo?.color||"#fff" }}>{nivelActivo?.label||"—"}</div>
                      </div>
                      {interpActivo && (
                        <>
                          <div>
                            <div style={{ fontSize:10, color:"rgba(255,255,255,0.5)", textTransform:"uppercase", letterSpacing:1, marginBottom:4 }}>Mejor Dimensión</div>
                            <div style={{ fontSize:14, fontWeight:700 }}>{interpActivo.mejor.d.nombre}</div>
                          </div>
                          <div>
                            <div style={{ fontSize:10, color:"rgba(255,255,255,0.5)", textTransform:"uppercase", letterSpacing:1, marginBottom:4 }}>Dimensión a Reforzar</div>
                            <div style={{ fontSize:14, fontWeight:700 }}>{interpActivo.peor.d.nombre}</div>
                          </div>
                        </>
                      )}
                    </div>
                  </div>
                );
              })()}

              {/* Radar + resultados por dimensión */}
              <div style={{ display:"grid", gridTemplateColumns:"320px 1fr", gap:18, marginBottom:18 }}>
                <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:14, padding:20, display:"flex", flexDirection:"column", alignItems:"center" }}>
                  <div style={{ fontSize:11, color:C.gris, letterSpacing:2, textTransform:"uppercase", marginBottom:12, alignSelf:"flex-start" }}>Gráfico Radar</div>
                  <RadarChart dims={dims} series={[{ data:datosActivos, color:tab==="final"?C.verde:C.azul, label:tab==="final"?"Final":"Inicial" }]} size={260}/>
                </div>
                <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:14, padding:20 }}>
                  <div style={{ fontSize:11, color:C.gris, letterSpacing:2, textTransform:"uppercase", marginBottom:14 }}>Resultados por Dimensión</div>
                  {dimRows.map(({d,pe,ps,indE:ie,indS:is})=>{
                    const pActivo = tab==="final" ? ps : pe;
                    const n = pActivo!==null?getNivel(pActivo):null;
                    const pct = pActivo!==null?a5to100(pActivo):0;
                    const ie2 = tab==="final" ? is : ie;
                    return (
                      <div key={d.id} style={{ marginBottom:14 }}>
                        <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:5 }}>
                          <span style={{ fontSize:13, color:C.oscuro, fontWeight:600 }}>{d.nombre}</span>
                          <div style={{ display:"flex", alignItems:"center", gap:8 }}>
                            {ie2 && <span style={{ fontSize:11, color:C.gris }}>{d.indicadorObjetivo.label.split("(")[0].trim()}: <strong style={{color:C.oscuro}}>{ie2}</strong></span>}
                            {n && <span style={{ fontSize:12, fontWeight:700, color:n.color, background:`${n.color}15`, padding:"2px 9px", borderRadius:5 }}>{fmtPunt(pActivo)} · {n.label}</span>}
                          </div>
                        </div>
                        <div style={{ height:7, background:C.fondo, borderRadius:4, overflow:"hidden" }}>
                          <div style={{ width:`${pct}%`, height:"100%", background:n?.color||C.gris, borderRadius:4, transition:"width 0.4s" }}/>
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>

              {/* Interpretación automática */}
              {(() => {
                const interpActivo2 = tab==="final" ? interpS : interpE;
                return interpActivo2 && (
                  <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:14, padding:24, marginBottom:18 }}>
                    <div style={{ fontSize:11, color:C.gris, letterSpacing:2, textTransform:"uppercase", marginBottom:14 }}>📋 Interpretación Automática</div>
                    <p style={{ fontSize:14, color:C.oscuro, lineHeight:1.8, margin:"0 0 18px 0", background:C.fondo, padding:16, borderRadius:10 }}>{interpActivo2.narrativa}</p>
                    <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fit,minmax(240px,1fr))", gap:16 }}>
                      <div style={{ background:`${C.verde}0A`, border:`1px solid ${C.verde}33`, borderRadius:10, padding:16 }}>
                        <div style={{ fontSize:12, fontWeight:700, color:C.verde, marginBottom:8 }}>✓ Principales Fortalezas</div>
                        {interpActivo2.fortalezas.map(f=>(
                          <div key={f.d.id} style={{ fontSize:13, color:C.oscuro, marginBottom:4 }}>{f.d.nombre} <span style={{ color:C.gris, fontSize:11 }}>({fmtPunt(f.prom)})</span></div>
                        ))}
                      </div>
                      <div style={{ background:"#FFF3E8", border:"1px solid #E67E2233", borderRadius:10, padding:16 }}>
                        <div style={{ fontSize:12, fontWeight:700, color:"#D17A1F", marginBottom:8 }}>⚠ Principales Brechas</div>
                        {interpActivo2.brechas.map(f=>(
                          <div key={f.d.id} style={{ fontSize:13, color:C.oscuro, marginBottom:4 }}>{f.d.nombre} <span style={{ color:C.gris, fontSize:11 }}>({fmtPunt(f.prom)})</span></div>
                        ))}
                      </div>
                      <div style={{ background:`${C.azul}0A`, border:`1px solid ${C.azul}33`, borderRadius:10, padding:16 }}>
                        <div style={{ fontSize:12, fontWeight:700, color:C.azul, marginBottom:8 }}>🎯 Áreas Prioritarias</div>
                        {interpActivo2.prioritarias.map(f=>(
                          <div key={f.d.id} style={{ fontSize:13, color:C.oscuro, marginBottom:4 }}>{f.d.nombre}</div>
                        ))}
                      </div>
                    </div>
                  </div>
                );
              })()}

              {/* Escala */}
              <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:14, overflow:"hidden", marginBottom:18 }}>
                <div style={{ padding:"10px 20px", borderBottom:`1px solid ${C.borde}`, fontSize:10, letterSpacing:1, color:C.gris, textTransform:"uppercase", background:C.fondo }}>Clasificación de Madurez</div>
                <div style={{ display:"flex", flexWrap:"wrap", gap:8, padding:16 }}>
                  {NV_CFG.map((n,i)=>(
                    <span key={i} style={{ background:`${n.color}15`, color:n.color, padding:"5px 12px", borderRadius:6, fontSize:12, fontWeight:700 }}>{[0,21,41,61,81][i]}–{[20,40,60,80,100][i]}% · {n.label}</span>
                  ))}
                </div>
              </div>
            </>
          )}

          {tab==="comparativo" && esComparativa && (
            <ComparativoView dims={dims} infoGeneral={infoGeneral} datosE={datosE} datosS={datosS} indE={indE} indS={indS} pgE={pgE} pgS={pgS} nivelE={nivelE} nivelS={nivelS} conclusion={conclusion}/>
          )}
        </div>
      </div>
    </div>
  );
}

function ComparativoView({ dims, infoGeneral, datosE, datosS, indE, indS, pgE, pgS, nivelE, nivelS, conclusion }) {
  const deltaPct = (pgE!==null&&pgS!==null) ? (pgS-pgE) : null; // diferencia de puntaje
  const brechaG = calcBrecha(pgE, pgS);
  return (
    <>
      <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:14, padding:24, marginBottom:18 }}>
        <div style={{ fontSize:11, color:C.gris, letterSpacing:2, textTransform:"uppercase", marginBottom:6 }}>{infoGeneral.empresa}</div>
        <div style={{ fontSize:20, fontWeight:800, color:C.oscuro, marginBottom:18 }}>Informe Comparativo · Entrada vs. Salida</div>
        <div style={{ display:"grid", gridTemplateColumns:"repeat(3,1fr)", gap:14 }}>
          <div style={{ background:`${C.azul}0A`, border:`1px solid ${C.azul}33`, borderRadius:10, padding:16, textAlign:"center" }}>
            <div style={{ fontSize:10, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:6 }}>Puntaje Inicial</div>
            <div style={{ fontSize:30, fontWeight:800, color:C.azul }}>{fmtPunt(pgE,2)}</div>
            <div style={{ fontSize:11, color:nivelE?.color, fontWeight:700 }}>{nivelE?.label}</div>
          </div>
          <div style={{ background:`${C.verde}0A`, border:`1px solid ${C.verde}33`, borderRadius:10, padding:16, textAlign:"center" }}>
            <div style={{ fontSize:10, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:6 }}>Puntaje Final</div>
            <div style={{ fontSize:30, fontWeight:800, color:C.verde }}>{fmtPunt(pgS,2)}</div>
            <div style={{ fontSize:11, color:nivelS?.color, fontWeight:700 }}>{nivelS?.label}</div>
          </div>
          <div style={{ background:"#F5F0FA", border:"1px solid #9B59B633", borderRadius:10, padding:16, textAlign:"center" }}>
            <div style={{ fontSize:10, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:6 }}>Variación Total</div>
            <div style={{ fontSize:30, fontWeight:800, color:deltaPct>=0?"#9B59B6":"#E74C3C" }}>{fmtVar(deltaPct)}</div>
            <div style={{ fontSize:11, color:C.gris }}>{brechaG!==null?`${brechaG.toFixed(0)}% de brecha cerrada`:"—"}</div>
          </div>
        </div>
      </div>

      {/* Tabla comparativa */}
      <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:14, overflow:"hidden", marginBottom:18 }}>
        <div style={{ display:"grid", gridTemplateColumns:"2fr 1fr 1fr 1fr", padding:"10px 20px", borderBottom:`1px solid ${C.borde}`, fontSize:10, letterSpacing:1, color:C.gris, textTransform:"uppercase", background:C.fondo }}>
          <span>Dimensión</span><span style={{textAlign:"center"}}>Inicial</span><span style={{textAlign:"center"}}>Final</span><span style={{textAlign:"center"}}>Variación</span>
        </div>
        {dims.map((d,i)=>{
          const pe=pdim(d,datosE); const ps=pdim(d,datosS);
          const delta = (pe!==null&&ps!==null) ? (ps-pe) : null;
          return (
            <div key={d.id} style={{ display:"grid", gridTemplateColumns:"2fr 1fr 1fr 1fr", padding:"12px 20px", borderBottom:i<dims.length-1?`1px solid ${C.borde}`:"none", alignItems:"center" }}>
              <span style={{ fontSize:13, color:C.oscuro }}>{d.nombre}</span>
              <span style={{ textAlign:"center", fontSize:13, color:C.azul, fontWeight:700 }}>{pe!==null?`${fmtPunt(pe)}`:"—"}</span>
              <span style={{ textAlign:"center", fontSize:13, color:C.verde, fontWeight:700 }}>{ps!==null?`${fmtPunt(ps)}`:"—"}</span>
              <span style={{ textAlign:"center", fontSize:13, fontWeight:800, color:delta>=0?"#16A085":"#E74C3C" }}>{delta!==null?fmtVar(delta):"—"}</span>
            </div>
          );
        })}
      </div>

      {/* Radar comparativo */}
      <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:14, padding:20, marginBottom:18, display:"flex", flexDirection:"column", alignItems:"center" }}>
        <div style={{ fontSize:11, color:C.gris, letterSpacing:2, textTransform:"uppercase", marginBottom:12, alignSelf:"flex-start" }}>Radar Comparativo</div>
        <RadarChart dims={dims} series={[{data:datosE,color:C.azul,label:"Inicial"},{data:datosS,color:C.verde,label:"Final"}]} size={300}/>
        <div style={{ display:"flex", gap:20, marginTop:10 }}>
          <div style={{ display:"flex", alignItems:"center", gap:6 }}><div style={{width:10,height:10,borderRadius:"50%",background:C.azul}}/><span style={{fontSize:12,color:C.gris}}>Inicial</span></div>
          <div style={{ display:"flex", alignItems:"center", gap:6 }}><div style={{width:10,height:10,borderRadius:"50%",background:C.verde}}/><span style={{fontSize:12,color:C.gris}}>Final</span></div>
        </div>
      </div>

      {/* Evolución de indicadores cuantitativos */}
      <div style={{ background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:14, overflow:"hidden", marginBottom:18 }}>
        <div style={{ padding:"10px 20px", borderBottom:`1px solid ${C.borde}`, fontSize:10, letterSpacing:1, color:C.gris, textTransform:"uppercase", background:C.fondo }}>Evolución de Indicadores Cuantitativos</div>
        {dims.map((d,i)=>(
          <div key={d.id} style={{ display:"flex", justifyContent:"space-between", alignItems:"center", padding:"11px 20px", borderBottom:i<dims.length-1?`1px solid ${C.borde}`:"none" }}>
            <span style={{ fontSize:13, color:C.oscuro }}>{d.indicadorObjetivo.label}</span>
            <span style={{ fontSize:13, color:C.gris }}>
              <strong style={{color:C.azul}}>{indE?.[d.id]||"—"}</strong> → <strong style={{color:C.verde}}>{indS?.[d.id]||"—"}</strong>
            </span>
          </div>
        ))}
      </div>

      {/* Conclusión automática */}
      <div style={{ background:`linear-gradient(135deg,${C.headerBg},${C.azul})`, borderRadius:14, padding:24, color:"#fff", marginBottom:18 }}>
        <div style={{ fontSize:11, letterSpacing:2, textTransform:"uppercase", color:"rgba(255,255,255,0.6)", marginBottom:12 }}>📝 Conclusión Automática</div>
        <p style={{ fontSize:14, lineHeight:1.8, margin:0 }}>{conclusion}</p>
      </div>
    </>
  );
}

/* ══════════════════════════════════════════════════════════════
   DESCARGA DE PDFs — generación real de archivos (no diálogo de impresión)
   Usa html2canvas + jsPDF para producir un Blob real, descargable con
   un solo clic y empaquetable en .zip (JSZip) cuando hay varias fichas.
══════════════════════════════════════════════════════════════ */

function sanitizarNombreArchivo(txt) {
  return (txt || "Sin_nombre")
    .normalize("NFD").replace(/[\u0300-\u036f]/g, "") // quita tildes
    .replace(/[^a-zA-Z0-9]+/g, "_")
    .replace(/^_+|_+$/g, "")
    .slice(0, 60) || "Sin_nombre";
}

function formatearFechaArchivo(date = new Date()) {
  const y = date.getFullYear();
  const m = String(date.getMonth()+1).padStart(2,"0");
  const d = String(date.getDate()).padStart(2,"0");
  return `${y}-${m}-${d}`;
}

function nombreArchivoFicha(tipo, empresa, fecha = new Date()) {
  const prefijo = { mentoria:"Ficha_Mentoria", inicial:"Ficha_Diagnostico_Inicial", final:"Ficha_Diagnostico_Final", comparativo:"Ficha_Comparativa", dashboard:"Dashboard" }[tipo] || "Documento";
  return `${prefijo}_${sanitizarNombreArchivo(empresa)}_${formatearFechaArchivo(fecha)}.pdf`;
}

/* Renderiza HTML en un iframe oculto y espera a que cargue (imágenes, fuentes) */
/* ── Carga perezosa de librerías de generación de PDF/ZIP vía CDN (sin tocar package.json) ── */
let _descargaLibsPromise = null;
function cargarLibsDescarga() {
  if (_descargaLibsPromise) return _descargaLibsPromise;
  const cargarScript = (src) => new Promise((resolve, reject) => {
    if (document.querySelector(`script[src="${src}"]`)) { resolve(); return; }
    const s = document.createElement("script");
    s.src = src; s.async = true;
    s.onload = () => resolve();
    s.onerror = () => reject(new Error("No se pudo cargar la librería: " + src));
    document.head.appendChild(s);
  });
  _descargaLibsPromise = (async () => {
    if (!window.JSZip) await cargarScript("https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js");
    if (!window.html2canvas) await cargarScript("https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js");
    if (!window.jsPDF && !window.jspdf?.jsPDF) await cargarScript("https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js");
    if (!window.jsPDF && window.jspdf?.jsPDF) window.jsPDF = window.jspdf.jsPDF; // normaliza el nombre global usado en el resto del código
  })();
  return _descargaLibsPromise;
}

function renderizarEnIframeOculto(html) {
  return new Promise((resolve, reject) => {
    const iframe = document.createElement("iframe");
    iframe.style.cssText = "position:fixed;left:-99999px;top:0;width:1240px;height:1754px;border:none;background:#fff;";
    document.body.appendChild(iframe);
    const doc = iframe.contentDocument || iframe.contentWindow.document;
    doc.open(); doc.write(html); doc.close();
    const limpiar = () => { if (document.body.contains(iframe)) document.body.removeChild(iframe); };
    iframe.onload = () => setTimeout(() => resolve({ iframe, doc, limpiar }), 500);
    setTimeout(() => resolve({ iframe, doc, limpiar }), 1800); // fallback si onload no dispara
  });
}

/* Convierte HTML (una o varias "páginas" .pg) en un Blob PDF real usando html2canvas + jsPDF */
async function htmlToPdfBlob(html, { pageSelector = null, orientacion = "portrait" } = {}) {
  await cargarLibsDescarga();
  const { doc, limpiar } = await renderizarEnIframeOculto(html);
  try {
    const paginas = pageSelector ? Array.from(doc.querySelectorAll(pageSelector)) : [doc.body];
    if (paginas.length === 0) paginas.push(doc.body);
    const pdf = new jsPDF({ orientation: orientacion, unit: "mm", format: "a4" });
    const pageW = pdf.internal.pageSize.getWidth();
    const pageH = pdf.internal.pageSize.getHeight();
    for (let i = 0; i < paginas.length; i++) {
      const canvas = await html2canvas(paginas[i], { scale: 2, useCORS: true, backgroundColor: "#ffffff", logging: false });
      const imgData = canvas.toDataURL("image/jpeg", 0.92);
      const imgH = (canvas.height * pageW) / canvas.width;
      if (i > 0) pdf.addPage();
      // Si el contenido es más alto que la página, se ajusta al ancho (una imagen por página, sin cortar)
      const alturaFinal = Math.min(imgH, pageH);
      pdf.addImage(imgData, "JPEG", 0, 0, pageW, alturaFinal);
    }
    return pdf.output("blob");
  } finally {
    limpiar();
  }
}

function descargarBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = filename;
  document.body.appendChild(a); a.click(); document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 4000);
}

/* ── Centro de Descargas: historial liviano (metadata, no los PDFs en sí) en localStorage ── */
const HISTORIAL_DESCARGAS_KEY = "historial-descargas-v1";
const HISTORIAL_DESCARGAS_MAX = 40;

function registrarDescarga(entry) {
  try {
    const actual = JSON.parse(localStorage.getItem(HISTORIAL_DESCARGAS_KEY) || "[]");
    const nuevo = [{ ...entry, id: Date.now()+"_"+Math.random().toString(36).slice(2), fecha: new Date().toISOString() }, ...actual].slice(0, HISTORIAL_DESCARGAS_MAX);
    localStorage.setItem(HISTORIAL_DESCARGAS_KEY, JSON.stringify(nuevo));
  } catch(e) { /* best-effort */ }
}
function leerHistorialDescargas() {
  try { return JSON.parse(localStorage.getItem(HISTORIAL_DESCARGAS_KEY) || "[]"); } catch(e) { return []; }
}

/* Genera + descarga un PDF y lo registra en el Centro de Descargas — punto único usado en toda la app */
async function descargarFichaPDF(html, { tipo, empresa, programaId, programaNombre, diagId, pageSelector, orientacion }) {
  const filename = nombreArchivoFicha(tipo, empresa);
  const blob = await htmlToPdfBlob(html, { pageSelector, orientacion });
  descargarBlob(blob, filename);
  registrarDescarga({ tipo, empresa, programaId, programaNombre, diagId, filename });
  return filename;
}

/* ── Abre HTML como PDF vía diálogo de impresión (fallback, ya no se usa en los flujos principales) ── */
function openPDF(htmlContent) {
  const iframe = document.createElement("iframe");
  iframe.style.cssText = "position:fixed;width:0;height:0;border:none;left:-9999px;top:-9999px;";
  document.body.appendChild(iframe);
  const doc = iframe.contentDocument || iframe.contentWindow.document;
  doc.open();
  doc.write(htmlContent);
  doc.close();
  iframe.onload = () => {
    setTimeout(() => {
      iframe.contentWindow.focus();
      iframe.contentWindow.print();
      setTimeout(() => { if(document.body.contains(iframe)) document.body.removeChild(iframe); }, 2000);
    }, 800);
  };
  setTimeout(() => {
    if (document.body.contains(iframe)) {
      iframe.contentWindow.focus();
      iframe.contentWindow.print();
      setTimeout(() => { if(document.body.contains(iframe)) document.body.removeChild(iframe); }, 2000);
    }
  }, 2500);
}

/* ═══════════════════════════════════════════
   FICHA DE MENTORÍA — formato de datos, tramos de color y síntesis
═══════════════════════════════════════════ */
const NO_INFORMADO = "No informado";
const SIGLAS_LEGALES = { spa:"SpA", ltda:"Ltda.", eirl:"EIRL", sa:"S.A.", cia:"Cía.", srl:"SRL", sac:"S.A.C." };
const PALABRAS_MENORES = new Set(["y","e","o","u","de","del","la","las","los","el","en","a","al","con","por","para"]);

// Quita espacios repetidos y caracteres sueltos (barras, guiones, comas…) al inicio o al final
function limpiarTexto(s) {
  return String(s ?? "").replace(/\s+/g, " ").trim()
    .replace(/^[\s\/\\|,;:\-–—_]+/, "")
    .replace(/[\s\/\\|,;:\-–—_]+$/, "")
    .trim();
}

// "SILVA Y MORALES SPA /" → "Silva y Morales SpA".
// Si el texto ya viene con mayúsculas y minúsculas mezcladas, solo se corrigen las siglas legales.
function capitalizarNombre(s, { siglasLegales = false } = {}) {
  const base = limpiarTexto(s);
  if (!base) return "";
  const yaMixto = /[a-záéíóúñü]/.test(base) && /[A-ZÁÉÍÓÚÑÜ]/.test(base);
  const partes = base.split(/(\s+|-)/);
  const esSeparador = (t) => !t || /^(\s+|-)$/.test(t);
  const ultimas = new Set(partes.map((t, i) => esSeparador(t) ? -1 : i).filter(i => i >= 0).slice(-2));
  let primera = true;
  return partes.map((tok, i) => {
    if (esSeparador(tok)) return tok;
    const esPrimera = primera; primera = false;
    const clave = tok.toLowerCase().replace(/[.,)]/g, "");
    if (siglasLegales && ultimas.has(i) && SIGLAS_LEGALES[clave]) return SIGLAS_LEGALES[clave];
    if (yaMixto || /\d/.test(tok)) return tok;
    const minus = tok.toLowerCase();
    if (!esPrimera && PALABRAS_MENORES.has(minus)) return minus;
    if (tok.length <= 4 && !/[aeiouáéíóú]/i.test(tok) && /^[A-Za-zÁÉÍÓÚÑ.&]+$/.test(tok)) return tok.toUpperCase(); // siglas: CYC, MRO
    return minus.replace(/[a-záéíóúñü]/, m => m.toUpperCase());
  }).join("");
}

// El criterio de la pregunta solo se muestra si tiene contenido real (no vacío ni el texto de relleno "Criterio")
const criterioUtil = (c) => { const t = limpiarTexto(c); return t && t.toLowerCase() !== "criterio" ? t : ""; };

const capitalizarFrase = (s) => { const t = limpiarTexto(s); return t ? t.charAt(0).toUpperCase() + t.slice(1) : ""; };

// Facturación: siempre "$X millones". Valores ≥ 1.000.000 se interpretan como pesos; los menores, como millones (MM$).
function formatearFacturacion(valor) {
  const raw = limpiarTexto(valor);
  if (!raw) return NO_INFORMADO;
  let t = raw.replace(/\$|mm|millones?|\s/gi, "");
  if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(t)) t = t.replace(/\./g, "").replace(",", ".");
  else if (/^\d+([.,]\d+)?$/.test(t)) t = t.replace(",", ".");
  else return raw;
  const n = parseFloat(t);
  if (!isFinite(n) || n <= 0) return NO_INFORMADO;
  const millones = n >= 1000000 ? n / 1000000 : n;
  const miles = (x) => String(x).replace(/\B(?=(\d{3})+(?!\d))/g, ".");
  const texto = millones >= 100 ? miles(Math.round(millones)) : String(Math.round(millones * 10) / 10).replace(".", ",");
  return `$${texto} millones`;
}

function formatearWeb(w) {
  const t = limpiarTexto(w).replace(/^https?:\/\//i, "").replace(/\/+$/, "").toLowerCase();
  return t || NO_INFORMADO;
}

// Tramos de color FIJOS (se usan igual en barras, tarjetas, etiquetas y leyenda de la ficha)
const TRAMOS_FICHA = [
  { max: 25,  rango: "1.0–2.0",   label: "Crítico",       color: "#D64545", texto: "#B03030" },
  { max: 50,  rango: "2.1–3.0",  label: "Inicial",       color: "#E8832A", texto: "#B5560E" },
  { max: 75,  rango: "3.1–4.0",  label: "En desarrollo", color: "#E3B505", texto: "#8A6A00" },
  { max: 100, rango: "4.1–5.0", label: "Consolidado",   color: "#2E9E5B", texto: "#1E7A44" },
];
const tramoFicha = (pct) => TRAMOS_FICHA.find(t => pct <= t.max) || TRAMOS_FICHA[TRAMOS_FICHA.length - 1];

// Síntesis de 3 frases: cómo está la empresa, cuál es su mayor brecha y cuál es el primer paso de la mentoría
function generarSintesisMentoria(dims, datos, nombreEmpresa) {
  const filas = dims.map(d => { const prom = pdim(d, datos || {}); return prom === null ? null : { d, prom, pct: a5to100(prom) }; }).filter(Boolean);
  if (!filas.length) return "";
  const pgPct = a5to100(pglobal(dims, datos || {}));
  const orden = [...filas].sort((a, b) => a.prom - b.prom);
  const peor = orden[0], mejor = orden[orden.length - 1];
  const sujeto = nombreEmpresa || "La empresa";

  let s1 = `${sujeto} alcanza un puntaje de ${fmtPunt(pglobal(dims, datos || {}), 2)} (${tramoFicha(pgPct).label.toLowerCase()})`;
  s1 += mejor.d !== peor.d ? `, con su mejor desempeño en ${mejor.d.nombre} (${fmtPunt(mejor.prom)}).` : ".";

  const respondidas = peor.d.preguntas
    .filter(p => p.cuentaParaPuntaje !== false && typeof (datos || {})[p.id] === "number")
    .sort((a, b) => datos[a.id] - datos[b.id]);
  const debil = respondidas[0];
  const desc = debil ? limpiarTexto((debil.niveles || [])[datos[debil.id] - 1]).replace(/\.$/, "") : "";
  const descMin = desc ? desc.charAt(0).toLowerCase() + desc.slice(1) : "";

  const s2 = peor.pct >= 76
    ? `Todas sus dimensiones superan los 4 puntos; la de menor puntaje es ${peor.d.nombre} (${fmtPunt(peor.prom)}).`
    : `Su mayor brecha está en ${peor.d.nombre} (${fmtPunt(peor.prom)})${descMin ? `: ${descMin}` : ""}.`;

  const crit = debil ? criterioUtil(debil.criterio) : "";
  const s3 = crit
    ? `Primer paso de la mentoría: abordar «${crit.charAt(0).toLowerCase() + crit.slice(1)}».`
    : `Primer paso de la mentoría: priorizar ${peor.d.nombre}.`;
  return [s1, s2, s3].join(" ");
}

function buildFichaMentorHTML(dims, infoGeneral, datosE, indE, programa, objetivoCustom, focoCustom, sintesisCustom, notaCustom) {
  const logoCidere     = CIDERE_LOGO_B64;
  const logoPrograma   = programa?.logoUrl || "";
  const nombrePrograma = limpiarTexto(programa?.nombre) || "Programa";
  const pColor         = programa?.color || "#2B7BBF";
  const pDark          = "#1A2E45";
  const LBL            = "#4F6277"; // rótulos pequeños: más oscuros para que se lean bien impresos
  const pg      = pglobal(dims, datosE || {});
  const pgPct   = pg !== null ? a5to100(pg) : null;
  const tramoG  = pgPct !== null ? tramoFicha(pgPct) : null;
  const fecha   = new Date().toLocaleDateString("es-CL", { day:"2-digit", month:"long", year:"numeric" });

  // ── Datos de la empresa, normalizados (mismo formato y mismo término para lo que falta) ──
  const empresa       = capitalizarNombre(infoGeneral.empresa, { siglasLegales:true }) || NO_INFORMADO;
  const representante = capitalizarNombre(infoGeneral.respondente) || NO_INFORMADO;
  const cargo         = capitalizarNombre(infoGeneral.cargo) || NO_INFORMADO;
  const macrocat      = limpiarTexto(infoGeneral.rubro) || NO_INFORMADO;
  const tamano        = limpiarTexto(infoGeneral.tamano) || NO_INFORMADO;
  const facturacion   = formatearFacturacion(infoGeneral.facturacionTotal);
  const paginaWeb     = formatearWeb(infoGeneral.paginaWeb);
  const redes         = limpiarTexto(infoGeneral.tieneRedes) || NO_INFORMADO;
  const resumenEmp    = capitalizarFrase(infoGeneral.resumenEmpresa) || NO_INFORMADO;

  const dimRows = dims.map(d => {
    const prom  = pdim(d, datosE || {});
    const pct   = prom !== null ? a5to100(prom) : null;
    const tramo = pct !== null ? tramoFicha(pct) : null;
    const respuestas = d.preguntas.filter(p => p.cuentaParaPuntaje !== false).map(p => {
      const val = (datosE || {})[p.id];
      if (typeof val !== "number") return null;
      return { criterio: criterioUtil(p.criterio), descripcion: limpiarTexto((p.niveles || [])[val - 1]) || NO_INFORMADO, valor: val, tramo: tramoFicha(a5to100(val)) };
    }).filter(Boolean);
    return { d, prom, pct, tramo, respuestas };
  });

  const areasFortaleza = dimRows.filter(x => x.prom !== null && x.prom >= 3.5).sort((a,b) => b.prom - a.prom);
  const areasDebiles   = dimRows.filter(x => x.prom !== null && x.prom < 3.5).sort((a,b) => a.prom - b.prom);

  // Toda empresa debe tener al menos 1 área a trabajar en la mentoría (máx. 3).
  let areasParaTrabajar = areasDebiles.slice(0, 3).map(x => ({ ...x, tipoArea: "debil" }));
  if (areasParaTrabajar.length === 0) {
    const todasConDatos = dimRows.filter(x => x.prom !== null).sort((a,b) => a.prom - b.prom);
    if (todasConDatos.length > 0) areasParaTrabajar = [{ ...todasConDatos[0], tipoArea: "oportunidad" }];
  }

  const sintesis    = sintesisCustom || generarSintesisMentoria(dims, datosE || {}, empresa !== NO_INFORMADO ? empresa : "");
  const notaInterna = notaCustom || (infoGeneral.obsEnMentor ? limpiarTexto(infoGeneral.notaMentor || infoGeneral.observaciones || "") : "");

  const CSS = `
    @page{size:A4 portrait;margin:10mm 12mm}
    *{box-sizing:border-box;-webkit-print-color-adjust:exact!important;print-color-adjust:exact!important;color-adjust:exact!important;margin:0;padding:0}
    html,body{width:100%}
    body{font-family:'Segoe UI',Arial,sans-serif;color:#1C2B3A;font-size:24px;background:#fff;display:flex;flex-direction:column;padding:14px 26px;min-height:100vh}
    @media print{button,.no-print{display:none!important}}
    h1,h2,h3,p,ul,li{margin:0;padding:0}
    table{width:100%;border-collapse:collapse}
    [contenteditable]:focus{outline:5px dashed ${pColor}44;outline-offset:5px;border-radius:6px}
    @media print{[contenteditable]{outline:none!important}}
  `;

  // ── BARRAS POR DIMENSIÓN (color según el tramo fijo; sin íconos) ──
  const dimBarras = dimRows.map(({ d, prom, pct, tramo }) => {
    if (prom === null) return "";
    const esDebil = prom < 3.5;
    return `<div style="margin-bottom:11px;">
      <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:10px;margin-bottom:4px;">
        <span style="font-size:22px;color:#fff;font-weight:${esDebil?"700":"400"};line-height:1.25;flex:1;">${d.nombre}</span>
        <span style="font-size:22px;font-weight:700;color:#fff;flex-shrink:0;white-space:nowrap;">${fmtPunt(prom)}</span>
      </div>
      <div style="height:11px;background:rgba(255,255,255,0.18);border-radius:6px;">
        <div style="height:100%;width:${pct}%;background:${tramo.color};border-radius:6px;"></div>
      </div>
    </div>`;
  }).join("");

  const leyendaHTML = `<div style="display:flex;flex-wrap:wrap;gap:8px 20px;margin-top:8px;padding-top:14px;border-top:1px solid rgba(255,255,255,0.25);">
    ${TRAMOS_FICHA.map(t => `<span style="display:inline-flex;align-items:center;gap:8px;font-size:16px;color:#E9F1F8;white-space:nowrap;"><span style="width:13px;height:13px;border-radius:50%;background:${t.color};display:inline-block;"></span>${t.rango} ${t.label}</span>`).join("")}
  </div>`;

  // ── ÁREAS A TRABAJAR EN LA MENTORÍA (solo la frase, con viñeta de color) ──
  const renderAreaCard = ({ d, prom, pct, tramo, respuestas, tipoArea }, esPrincipal) => {
    const badge = esPrincipal
      ? `<span style="font-size:18px;background:#fff;color:${pDark};font-weight:700;padding:3px 12px;border-radius:6px;margin-top:7px;display:inline-block;">${tipoArea==="oportunidad"?"Área de oportunidad":"Dolor principal"}</span>`
      : "";
    const malas = respuestas.filter(r => r.valor <= 3).slice(0, esPrincipal ? 4 : 2);
    const fTitulo   = esPrincipal ? 30 : 21;
    const fPct      = esPrincipal ? 45 : 32;
    const fLabel    = esPrincipal ? "Situación detectada" : "Detalle";
    const fLabelSz  = esPrincipal ? 18 : 15;
    const fTextoSz  = esPrincipal ? 19 : 16;
    const padHeader = esPrincipal ? "14px 27px" : "10px 20px";
    const padBody   = esPrincipal ? "15px 27px" : "11px 20px";
    return `
    <div style="border:3px solid ${pColor}55;border-radius:18px;overflow:hidden;display:flex;flex-direction:column;height:100%;">
      <div style="background:${pColor};padding:${padHeader};display:flex;justify-content:space-between;align-items:center;flex-shrink:0;">
        <div>
          <div style="font-size:${fTitulo}px;font-weight:700;color:#fff;">${d.nombre}</div>
          ${badge}
        </div>
        <div style="text-align:right;">
          <div style="font-size:${fPct}px;font-weight:800;color:#fff;line-height:1;">${fmtPunt(prom)}</div>
          <div style="display:inline-block;margin-top:7px;background:#fff;color:${tramo.texto};font-size:${esPrincipal?18:15}px;font-weight:700;padding:2px 12px;border-radius:20px;">${tramo.label}</div>
        </div>
      </div>
      <div style="padding:${padBody};background:#fff;flex:1;display:flex;flex-direction:column;justify-content:center;">
        <div style="font-size:${fLabelSz}px;font-weight:700;color:${LBL};text-transform:uppercase;letter-spacing:2px;margin-bottom:12px;">${fLabel}</div>
        ${malas.length ? malas.map(r=>`<div style="font-size:${fTextoSz}px;color:#22364A;line-height:1.4;margin-bottom:9px;padding-left:16px;border-left:6px solid ${tramo.color};">${r.criterio ? `<strong style="color:#1C2B3A;">${r.criterio}:</strong> ` : ""}${r.descripcion}</div>`).join("") : `<div style="font-size:${fTextoSz}px;color:#5F6F80;font-style:italic;">Sin observaciones puntuales registradas en esta dimensión.</div>`}
      </div>
    </div>`;
  };
  const [areaPrincipal, ...areasSecundarias] = areasParaTrabajar;
  const areaPrincipalHTML = areaPrincipal ? renderAreaCard(areaPrincipal, true) : "";
  const areasSecundariasHTML = areasSecundarias.map(a => renderAreaCard(a, false)).join("");

  // ── FORTALEZAS (el % usa el color de su tramo) ──
  const fortalezasHTML = areasFortaleza.slice(0,4).map(({ d, prom, pct, tramo }) =>
    `<div style="display:flex;justify-content:space-between;align-items:center;padding:7px 18px;background:#fff;border:1px solid #DCE5EE;border-radius:11px;">
      <span style="font-size:22px;font-weight:600;color:#1C2B3A;">${d.nombre}</span>
      <span style="font-size:22px;font-weight:700;color:${tramo.texto};">${fmtPunt(prom)}</span>
    </div>`
  ).join("");

  // Espacio para el logo del programa: muestra el logo; si no hay (o no carga), deja un recuadro rotulado
  const logoProgramaHTML = `<div style="display:flex;align-items:center;flex-shrink:0;">
      ${logoPrograma ? `<img src="${logoPrograma}" ${/^data:/.test(logoPrograma)?"":'crossorigin="anonymous" '}alt="" style="height:52px;max-width:230px;object-fit:contain;background:#fff;border-radius:10px;padding:5px 14px;" onerror="this.style.display='none';this.nextElementSibling.style.display='flex'"/>` : ""}
      <div style="display:${logoPrograma?"none":"flex"};height:52px;min-width:170px;padding:0 18px;border:2px dashed rgba(255,255,255,0.5);border-radius:10px;align-items:center;justify-content:center;font-size:14px;letter-spacing:1px;color:rgba(255,255,255,0.8);">LOGO ${nombrePrograma.toUpperCase()}</div>
    </div>`;

  return `<!DOCTYPE html><html lang="es"><head><meta charset="UTF-8"/>
  <title>Ficha Mentoría – ${empresa}</title>
  <style>${CSS}</style>
  </head><body>

  <!-- ══ ENCABEZADO: logos + nombre de la empresa como título ══ -->
  <div style="background:${pDark};padding:18px 28px;border-radius:18px;margin-bottom:18px;display:flex;justify-content:space-between;align-items:center;gap:16px;flex-wrap:nowrap;">
    <div style="display:flex;align-items:center;gap:20px;min-width:0;">
      ${logoCidere ? `<img src="${logoCidere}" style="height:52px;object-fit:contain;flex-shrink:0;" alt="CIDERE"/>` : `<span style="font-size:26px;font-weight:800;color:#fff;flex-shrink:0;">CIDERE Biobío</span>`}
      <div style="width:2px;height:52px;background:rgba(255,255,255,0.25);flex-shrink:0;"></div>
      ${logoProgramaHTML}
      <div style="border-left:2px solid rgba(255,255,255,0.2);padding-left:20px;min-width:0;">
        <div style="font-size:14px;color:#C9E3F6;letter-spacing:1.2px;margin-bottom:5px;">FICHA DE PREPARACIÓN · MENTORÍA ${nombrePrograma.toUpperCase()}</div>
        <div style="font-size:${empresa.length>42?24:30}px;font-weight:800;color:#fff;line-height:1.15;">${empresa}</div>
      </div>
    </div>
    <div style="text-align:right;flex-shrink:0;">
      <div style="font-size:15px;color:#C9E3F6;white-space:nowrap;">CONFIDENCIAL · ${fecha.toUpperCase()}</div>
    </div>
  </div>

  <!-- ══ FILA 1: EMPRESA (con su resumen) + MADUREZ ══ -->
  <div style="display:grid;grid-template-columns:1.35fr 1fr;gap:22px;margin-bottom:18px;">

    <div style="background:#F5F8FB;border:2px solid #DCE5EE;border-radius:18px;padding:22px 30px;display:flex;flex-direction:column;">
      <div style="font-size:18px;font-weight:700;color:${LBL};letter-spacing:2px;margin-bottom:10px;">EMPRESA</div>
      <div style="font-size:26px;font-weight:800;color:#1C2B3A;line-height:1.2;margin-bottom:4px;" contenteditable="true">${representante}</div>
      <div style="font-size:19px;color:#3F5870;margin-bottom:14px;line-height:1.3;" contenteditable="true">${cargo}</div>
      <div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:14px;margin-bottom:14px;">
        ${[["Macrocategoría",macrocat],["Tamaño",tamano],["Facturación 2025",facturacion]].map(([l,v])=>`<div style="background:#fff;border-radius:11px;padding:12px 16px;border:2px solid #DCE5EE;">
          <div style="font-size:16px;font-weight:700;color:${LBL};margin-bottom:5px;letter-spacing:0.5px;">${l.toUpperCase()}</div>
          <div style="font-size:21px;font-weight:600;color:#1C2B3A;line-height:1.25;" contenteditable="true">${v}</div>
        </div>`).join("")}
      </div>
      <div style="display:grid;grid-template-columns:1.4fr 1fr;gap:14px;margin-bottom:14px;">
        ${[["Página web",paginaWeb],["Redes sociales activas",redes]].map(([l,v])=>`<div style="background:#fff;border-radius:11px;padding:12px 16px;border:2px solid #DCE5EE;">
          <div style="font-size:16px;font-weight:700;color:${LBL};margin-bottom:5px;letter-spacing:0.5px;">${l.toUpperCase()}</div>
          <div style="font-size:21px;font-weight:600;color:#1C2B3A;line-height:1.25;word-break:break-word;" contenteditable="true">${v}</div>
        </div>`).join("")}
      </div>
      <div style="background:#fff;border-radius:11px;padding:12px 16px;border:2px solid #DCE5EE;flex:1;">
        <div style="font-size:16px;font-weight:700;color:${LBL};margin-bottom:5px;letter-spacing:0.5px;">RESUMEN DE LA EMPRESA</div>
        <div style="font-size:21px;color:#1C2B3A;line-height:1.45;" contenteditable="true">${resumenEmp}</div>
      </div>
    </div>

    <div style="background:${pDark};border-radius:18px;padding:22px 30px;">
      <div style="font-size:18px;font-weight:700;color:#C9E3F6;letter-spacing:2px;margin-bottom:8px;">PUNTAJE GENERAL</div>
      <div style="display:flex;align-items:flex-end;gap:18px;margin-bottom:18px;">
        <div style="font-size:76px;font-weight:800;color:${tramoG?tramoG.color:"#fff"};line-height:1;">${fmtPunt(pg,2)}</div>
        ${tramoG?`<div style="font-size:27px;font-weight:700;color:${tramoG.color};margin-bottom:14px;">${tramoG.label}</div>`:""}
      </div>
      ${dimBarras}
      ${leyendaHTML}
    </div>
  </div>

  <!-- ══ SÍNTESIS (antes del área prioritaria) ══ -->
  <div style="background:#F5F8FB;border:2px solid #DCE5EE;border-radius:18px;padding:18px 29px;margin-bottom:18px;">
      <div style="font-size:18px;font-weight:700;color:${LBL};text-transform:uppercase;letter-spacing:2px;margin-bottom:10px;">Síntesis diagnóstica</div>
      <p style="font-size:20px;color:#1C2B3A;line-height:1.5;" contenteditable="true">${sintesis}</p>
    </div>

  <!-- ══ ÁREA PRIORITARIA ══ -->
  <div style="margin-bottom:16px;">
    <div style="font-size:18px;font-weight:700;color:${LBL};text-transform:uppercase;letter-spacing:2px;margin-bottom:12px;">Área prioritaria a trabajar en la mentoría</div>
    <div style="margin-bottom:${areasSecundarias.length?"16px":"0"};">${areaPrincipalHTML}</div>
    ${areasSecundarias.length ? `
    <div style="font-size:15px;font-weight:700;color:${LBL};text-transform:uppercase;letter-spacing:1.5px;margin-bottom:10px;">Otras áreas a considerar</div>
    <div style="display:grid;grid-template-columns:repeat(${areasSecundarias.length===1?1:2},1fr);gap:16px;">
      ${areasSecundariasHTML}
    </div>` : ""}
  </div>

  <!-- ══ FORTALEZAS Y NOTA PARA EL MENTOR ══ -->
  <div style="flex:1;display:flex;flex-direction:column;justify-content:flex-start;">
    ${(areasFortaleza.length>0 || notaInterna) ? `
    <div style="display:grid;grid-template-columns:${areasFortaleza.length>0 && notaInterna ? "1fr 1fr" : "1fr"};gap:18px;">
      ${areasFortaleza.length>0?`<div style="background:#F5F8FB;border:2px solid #DCE5EE;border-radius:18px;padding:14px 29px;">
        <div style="font-size:18px;font-weight:700;color:#1E7A44;text-transform:uppercase;letter-spacing:2px;margin-bottom:10px;">Fortalezas</div>
        <div style="display:grid;grid-template-columns:${notaInterna?"1fr":"1fr 1fr"};gap:10px 14px;">${fortalezasHTML}</div>
      </div>`:""}
      ${notaInterna?`<div style="background:#FFFBF0;border-radius:18px;padding:22px 29px;border-left:6px solid #E8A020;">
        <div style="font-size:18px;font-weight:700;color:#7A5C10;text-transform:uppercase;letter-spacing:2px;margin-bottom:6px;">Nota para el mentor</div>
        <div style="font-size:15px;color:#7A5C10;margin-bottom:14px;">Disposición, expectativas y poder de decisión de quien participa</div>
        <div style="font-size:22px;color:#1C2B3A;line-height:1.5;" contenteditable="true">${notaInterna}</div>
      </div>`:""}
    </div>`:""}
  </div>

  <!-- ══ PIE ══ -->
  <div style="display:flex;justify-content:space-between;border-top:2px solid #DCE5EE;padding-top:10px;margin-top:6px;flex-shrink:0;">
    <span style="font-size:17px;color:#5F6F80;">Documento confidencial · CIDERE Biobío · Programa ${nombrePrograma}</span>
    <span style="font-size:17px;color:#5F6F80;">${fecha}</span>
  </div>

  </body></html>`;
}

function buildFichaIndividualHTML(dims, infoGeneral, datos, inds, programa, esSalida) {
  const logoCidere = CIDERE_LOGO_B64;
  const logoEmpresaPrograma = programa?.logoUrl||"";
  const pColor = programa?.color || "#2B7BBF";
  const pDark = "#1A2E45";
  const pg = pglobal(dims, datos||{});
  const nivel = pg!==null ? getNivel(pg) : null;
  const interp = generarInterpretacion(dims, datos||{});
  const fecha = new Date().toLocaleDateString("es-CL",{day:"2-digit",month:"long",year:"numeric"});

  const CSS = `
    @page{size:A4 portrait;margin:10mm 12mm}
    *{box-sizing:border-box;-webkit-print-color-adjust:exact!important;print-color-adjust:exact!important;color-adjust:exact!important;margin:0;padding:0}
    html,body{width:100%}
    body{font-family:'Segoe UI',Arial,sans-serif;color:#1C2B3A;font-size:24px;background:#fff;display:flex;flex-direction:column;padding:20px 26px}
    @media print{button,.no-print{display:none!important}}
    h1,h2,h3,p{margin:0;padding:0}
    table{width:100%;border-collapse:collapse}
  `;

  const dimBarras = dims.map(d => {
    const p = pdim(d,datos||{}); const pct=p!==null?a5to100(p):0; const n=p!==null?getNivel(p):null;
    const esDebil = p!==null && p<3.5;
    return `<div style="margin-bottom:16px;">
      <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:10px;margin-bottom:5px;">
        <span style="font-size:22px;color:#fff;font-weight:${esDebil?"700":"400"};opacity:${esDebil?"1":"0.8"};line-height:1.25;flex:1;">${d.nombre}</span>
        <span style="font-size:22px;font-weight:700;color:#fff;flex-shrink:0;">${fmtPunt(p)}</span>
      </div>
      <div style="height:11px;background:rgba(255,255,255,0.15);border-radius:6px;">
        <div style="height:100%;width:${pct}%;background:${n?.color||"rgba(255,255,255,0.7)"};border-radius:6px;"></div>
      </div>
    </div>`;
  }).join("");

  const tablaFilas = dims.map(d => {
    const p = pdim(d,datos||{}); const n=p!==null?getNivel(p):null; const pct=p!==null?a5to100(p):0;
    return `<tr>
      <td style="padding:14px 18px;border-bottom:1px solid #EEF3F8;font-size:22px;font-weight:600;">${d.nombre}</td>
      <td style="padding:14px 18px;border-bottom:1px solid #EEF3F8;text-align:center;font-size:22px;font-weight:700;color:${n?n.color:"#999"};">${fmtPunt(p)}</td>
      <td style="padding:14px 18px;border-bottom:1px solid #EEF3F8;text-align:center;">${n?`<span style="background:${n.color}18;color:${n.color};font-weight:700;padding:5px 16px;border-radius:6px;font-size:18px;">${n.label}</span>`:"—"}</td>
    </tr>`;
  }).join("");

  const fortalezasHTML = interp ? interp.fortalezas.map(f=>
    `<div style="display:flex;align-items:center;gap:8px;margin-bottom:10px;"><span style="color:#3BAD8A;font-weight:700;font-size:20px;">✓</span><span style="font-size:19px;color:#1C2B3A;">${f.d.nombre} <span style="color:#3BAD8A;font-weight:600;">(${fmtPunt(f.prom)})</span></span></div>`
  ).join("") : "";
  const brechasHTML = interp ? interp.brechas.map(f=>
    `<div style="display:flex;align-items:center;gap:8px;margin-bottom:10px;"><span style="color:#E67E22;font-weight:700;font-size:20px;">▲</span><span style="font-size:19px;color:#1C2B3A;">${f.d.nombre} <span style="color:#E67E22;font-weight:600;">(${fmtPunt(f.prom)})</span></span></div>`
  ).join("") : "";
  const prioridadesHTML = interp ? interp.prioritarias.map(f=>
    `<div style="display:flex;align-items:center;gap:8px;margin-bottom:10px;"><span style="color:${pColor};font-weight:700;font-size:20px;">›</span><span style="font-size:19px;color:#1C2B3A;">${f.d.nombre}</span></div>`
  ).join("") : "";

  return `<!DOCTYPE html><html lang="es"><head><meta charset="UTF-8"/>
  <title>${infoGeneral.empresa||"Ficha"} · Diagnóstico CIDERE</title>
  <style>${CSS}</style>
  </head><body>

  <!-- ══ ENCABEZADO ══ -->
  <div style="background:${pDark};padding:20px 28px;border-radius:18px;margin-bottom:22px;display:flex;justify-content:space-between;align-items:center;gap:16px;flex-wrap:nowrap;">
    <div style="display:flex;align-items:center;gap:20px;min-width:0;">
      ${logoCidere?`<img src="${logoCidere}" style="height:52px;object-fit:contain;flex-shrink:0;" alt="CIDERE"/>`:`<span style="font-size:26px;font-weight:800;color:#fff;flex-shrink:0;">CIDERE Biobío</span>`}
      ${logoEmpresaPrograma?`<div style="width:2px;height:52px;background:rgba(255,255,255,0.2);flex-shrink:0;"></div><img src="${logoEmpresaPrograma}" style="height:52px;object-fit:contain;background:rgba(255,255,255,0.92);border-radius:10px;padding:5px 14px;flex-shrink:0;" alt="${programa?.nombre||''}"/>`:""}
      <div style="border-left:2px solid rgba(255,255,255,0.15);padding-left:20px;min-width:0;">
        <div style="font-size:13px;color:#90C8F0;letter-spacing:1.2px;margin-bottom:5px;">${(programa?.nombre||"PROGRAMA").toUpperCase()} · FICHA DE DIAGNÓSTICO</div>
        <div style="font-size:28px;font-weight:800;color:#fff;">${esSalida?"📊 Diagnóstico Final":"📋 Diagnóstico Inicial"}</div>
      </div>
    </div>
    <div style="text-align:right;flex-shrink:0;">
      <div style="font-size:14px;color:#90C8F0;white-space:nowrap;">${fecha.toUpperCase()}</div>
    </div>
  </div>

  <!-- ══ EMPRESA ══ -->
  <div style="background:#F5F8FB;border:2px solid #E4EBF2;border-radius:18px;padding:26px 32px;margin-bottom:22px;display:flex;align-items:center;gap:20px;">
    ${infoGeneral.logoEmpresa?`<img src="${infoGeneral.logoEmpresa}" style="height:60px;object-fit:contain;border-radius:8px;padding:3px 9px;border:1px solid #DDE6EF;flex-shrink:0;" alt="${infoGeneral.empresa}"/>`:""}
    <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:18px;flex:1;">
      ${[["Empresa",infoGeneral.empresa||"—"],["Representante",infoGeneral.respondente||"—"],["Cargo",infoGeneral.cargo||"—"],["Macrocategoría",infoGeneral.rubro||"—"]].map(([l,v])=>`
        <div>
          <div style="font-size:18px;color:#8A9BB0;letter-spacing:0.5px;margin-bottom:5px;">${l.toUpperCase()}</div>
          <div style="font-size:22px;font-weight:700;color:#1C2B3A;">${v}</div>
        </div>`).join("")}
    </div>
  </div>

  <!-- ══ PUNTAJE + BARRAS ══ -->
  <div style="background:${pDark};border-radius:18px;padding:26px 32px;margin-bottom:22px;display:grid;grid-template-columns:260px 1fr;gap:26px;align-items:center;">
    <div style="text-align:center;border-right:1px solid rgba(255,255,255,0.15);padding-right:26px;">
      <div style="font-size:18px;color:#90C8F0;letter-spacing:2px;margin-bottom:10px;">PUNTAJE GENERAL</div>
      <div style="font-size:76px;font-weight:800;color:${nivel?nivel.color:"#fff"};line-height:1;">${fmtPunt(pg,2)}</div>
      ${nivel?`<div style="font-size:20px;font-weight:700;color:${nivel.color};margin-top:8px;">${nivel.label}</div>`:""}
      <div style="margin-top:14px;height:6px;background:rgba(255,255,255,0.1);border-radius:5px;overflow:hidden;">
        <div style="height:100%;width:${pg!==null?a5to100(pg):0}%;background:${nivel?nivel.color:"#fff"};border-radius:5px;"></div>
      </div>
    </div>
    <div>${dimBarras}</div>
  </div>

  <!-- ══ TABLA DIMENSIONES ══ -->
  <div style="background:#fff;border:2px solid #E4EBF2;border-radius:18px;overflow:hidden;margin-bottom:22px;">
    <table>
      <thead><tr style="background:#EEF3F8;">
        <th style="padding:16px 18px;text-align:left;font-size:16px;color:#8A9BB0;text-transform:uppercase;font-weight:700;letter-spacing:1px;">Dimensión</th>
        <th style="padding:16px 18px;text-align:center;font-size:16px;color:#8A9BB0;text-transform:uppercase;font-weight:700;letter-spacing:1px;">Puntaje</th>
        <th style="padding:16px 18px;text-align:center;font-size:16px;color:#8A9BB0;text-transform:uppercase;font-weight:700;letter-spacing:1px;">Nivel</th>
      </tr></thead>
      <tbody>${tablaFilas}</tbody>
    </table>
  </div>

  <!-- ══ SÍNTESIS + FORTALEZAS + BRECHAS + PRIORIDADES ══ -->
  ${interp?`
  <div style="display:grid;grid-template-columns:2fr 1fr 1fr 1fr;gap:16px;margin-bottom:22px;">
    <div style="background:#F5F8FB;border:2px solid #E4EBF2;border-radius:18px;padding:20px 22px;">
      <div style="font-size:16px;font-weight:700;color:#8A9BB0;text-transform:uppercase;letter-spacing:1.5px;margin-bottom:14px;">📝 Síntesis</div>
      <p style="font-size:18px;color:#1C2B3A;line-height:1.6;">${interp.narrativa}</p>
    </div>
    <div style="background:#EAF7F2;border:2px solid #C5EAD8;border-radius:18px;padding:20px 22px;">
      <div style="font-size:16px;font-weight:700;color:#3BAD8A;text-transform:uppercase;letter-spacing:1.5px;margin-bottom:14px;">✓ Fortalezas</div>
      ${fortalezasHTML}
    </div>
    <div style="background:#FFF4EC;border:2px solid #F5D5B0;border-radius:18px;padding:20px 22px;">
      <div style="font-size:16px;font-weight:700;color:#D17A1F;text-transform:uppercase;letter-spacing:1.5px;margin-bottom:14px;">⚠ Brechas</div>
      ${brechasHTML}
    </div>
    <div style="background:${pColor}12;border:2px solid ${pColor}33;border-radius:18px;padding:20px 22px;">
      <div style="font-size:16px;font-weight:700;color:${pColor};text-transform:uppercase;letter-spacing:1.5px;margin-bottom:14px;">🎯 Prioridades</div>
      ${prioridadesHTML}
    </div>
  </div>`:""}

  <!-- ══ PIE ══ -->
  <div style="border-top:2px solid #E4EBF2;padding-top:14px;display:flex;justify-content:space-between;align-items:center;margin-top:auto;">
    <span style="font-size:16px;color:#A0B0C0;">Generado por CIDERE Biobío · Sistema de Diagnóstico de Capacidades</span>
    <span style="font-size:16px;color:#A0B0C0;">${fecha}</span>
  </div>

  </body></html>`;
}

function buildComparativoHTML(dims, infoGeneral, datosE, datosS, indE, indS, programa) {
  const logoCidere = CIDERE_LOGO_B64;
  const logoEmpresaPrograma = programa?.logoUrl||"";
  const pColor = programa?.color || "#2B7BBF";
  const pgE = pglobal(dims, datosE||{}); const pgS = pglobal(dims, datosS||{});
  const nivelE = pgE!==null?getNivel(pgE):null; const nivelS = pgS!==null?getNivel(pgS):null;
  const deltaPct = (pgE!==null&&pgS!==null) ? (pgS-pgE) : null; // diferencia de puntaje
  const brechaG = calcBrecha(pgE,pgS);
  const conclusion = generarConclusion(dims, datosE, datosS, infoGeneral.empresa);
  const fecha = new Date().toLocaleDateString("es-CL",{day:"2-digit",month:"long",year:"numeric"});

  const CSS = `
    @page{size:A4 portrait;margin:10mm 12mm}
    *{box-sizing:border-box;-webkit-print-color-adjust:exact!important;print-color-adjust:exact!important;color-adjust:exact!important}
    html,body{width:100%;font-family:'Segoe UI',Arial,sans-serif;color:#1C2B3A;font-size:10.5px;background:#fff}
    body{padding:14mm;display:flex;flex-direction:column;gap:16px}
    h1,h2,h3,p{margin:0}
    table{width:100%;border-collapse:collapse}
    @media print{button,.no-print{display:none!important}body{padding:0}}
  `;

  const dimBarras = dims.map(d => {
    const pe = pdim(d,datosE||{}); const ps = pdim(d,datosS||{});
    const pctE = pe!==null?a5to100(pe):0; const pctS = ps!==null?a5to100(ps):null;
    const n = ps!==null?getNivel(ps):(pe!==null?getNivel(pe):null);
    return `<div style="margin-bottom:10px;">
      <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:3px;">
        <span style="font-size:10.5px;color:rgba(255,255,255,0.9);">${d.nombre}</span>
        <span style="font-size:10px;font-weight:700;color:#fff;">${fmtPunt(pe)}${ps!==null?` → ${fmtPunt(ps)}`:""}</span>
      </div>
      <div style="position:relative;height:7px;background:rgba(255,255,255,0.15);border-radius:4px;">
        <div style="position:absolute;left:0;top:0;height:100%;width:${pctE}%;background:rgba(255,255,255,0.45);border-radius:4px;"></div>
        ${pctS!==null?`<div style="position:absolute;left:0;top:0;height:100%;width:${pctS}%;background:${n?n.color:"#fff"};border-radius:4px;opacity:0.9;"></div>`:""}
      </div>
    </div>`;
  }).join("");

  const tablaFilas = dims.map(d => {
    const pe=pdim(d,datosE||{}); const ps=pdim(d,datosS||{});
    const delta = (pe!==null&&ps!==null)?(ps-pe):null;
    const nE = pe!==null?getNivel(pe):null; const nS = ps!==null?getNivel(ps):null;
    return `<tr>
      <td style="padding:10px 12px;border-bottom:1px solid #EEF3F8;font-size:11px;font-weight:600;">${d.nombre}</td>
      <td style="padding:10px 12px;border-bottom:1px solid #EEF3F8;text-align:center;font-size:11px;font-weight:700;color:${nE?nE.color:"#999"};">${pe!==null?fmtPunt(pe):"—"}</td>
      <td style="padding:10px 12px;border-bottom:1px solid #EEF3F8;text-align:center;font-size:11px;font-weight:700;color:${nS?nS.color:"#999"};">${ps!==null?fmtPunt(ps):"—"}</td>
      <td style="padding:10px 12px;border-bottom:1px solid #EEF3F8;text-align:center;">${delta!==null?`<span style="background:${delta>=0?"#EAF7F2":"#FFF0F0"};color:${delta>=0?"#16A085":"#E74C3C"};font-weight:700;padding:3px 11px;border-radius:4px;font-size:10.5px;">${fmtVar(delta)}</span>`:"—"}</td>
    </tr>`;
  }).join("");

  const indicadoresFilas = dims.map(d=>`<tr>
    <td style="padding:9px 12px;border-bottom:1px solid #EEF3F8;font-size:10.5px;">${d.indicadorObjetivo.label}</td>
    <td style="padding:9px 12px;border-bottom:1px solid #EEF3F8;text-align:center;font-size:10.5px;"><strong style="color:${pColor}">${indE?.[d.id]||"—"}</strong> → <strong style="color:#3BAD8A">${indS?.[d.id]||"—"}</strong></td>
  </tr>`).join("");

  return `<!DOCTYPE html><html lang="es"><head><meta charset="UTF-8"/>
  <title>Comparativo · ${infoGeneral.empresa||"Sin nombre"}</title>
  <style>${CSS}</style>
  </head><body>

  <!-- ENCABEZADO -->
  <div style="background:#1A2E45;color:#fff;border-radius:10px;padding:14px 20px;margin-bottom:12px;display:flex;justify-content:space-between;align-items:center;">
    <div style="display:flex;align-items:center;gap:14px;">
      ${logoCidere?`<img src="${logoCidere}" style="height:38px;object-fit:contain;" alt="CIDERE"/>`:`<span style="font-size:15px;font-weight:800;">CIDERE Biobío</span>`}
      ${logoEmpresaPrograma?`<div style="width:1px;height:38px;background:rgba(255,255,255,0.25);"></div><img src="${logoEmpresaPrograma}" style="height:38px;object-fit:contain;background:rgba(255,255,255,0.92);border-radius:5px;padding:2px 8px;" alt="${programa?.nombre||''}"/>`:""}
      <div style="border-left:1px solid rgba(255,255,255,0.15);padding-left:14px;">
        <div style="font-size:8.5px;color:#90C8F0;text-transform:uppercase;letter-spacing:2px;margin-bottom:3px;">${programa?.nombre||"Programa"} · Ficha de Diagnóstico</div>
        <div style="font-size:17px;font-weight:800;">📈 Comparativo Inicial vs. Final</div>
      </div>
    </div>
    <div style="text-align:right;">
      <div style="font-size:8.5px;color:#90C8F0;text-transform:uppercase;letter-spacing:1px;">Fecha</div>
      <div style="font-size:13px;font-weight:700;">${fecha}</div>
    </div>
  </div>

  <!-- EMPRESA -->
  <div style="background:#F5F8FB;border:1px solid #E4EBF2;border-radius:10px;padding:14px 18px;margin-bottom:12px;display:flex;align-items:center;gap:16px;">
    ${infoGeneral.logoEmpresa?`<img src="${infoGeneral.logoEmpresa}" style="height:44px;object-fit:contain;border-radius:6px;padding:2px 7px;border:1px solid #DDE6EF;" alt="${infoGeneral.empresa}"/>`:""}
    <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:14px;flex:1;">
      ${[["Empresa",infoGeneral.empresa||"—"],["Representante",infoGeneral.respondente||"—"],["Cargo",infoGeneral.cargo||"—"],["Macrocategoría",infoGeneral.rubro||"—"]].map(([l,v])=>`
        <div>
          <div style="font-size:8.5px;color:#8A9BB0;text-transform:uppercase;letter-spacing:0.5px;margin-bottom:3px;">${l}</div>
          <div style="font-size:12px;font-weight:700;color:#1C2B3A;">${v}</div>
        </div>`).join("")}
    </div>
  </div>

  <!-- PUNTAJES + BARRAS -->
  <div style="background:#1A2E45;border-radius:10px;padding:16px 20px;margin-bottom:12px;display:grid;grid-template-columns:150px 1fr;gap:22px;align-items:center;">
    <div style="text-align:center;border-right:1px solid rgba(255,255,255,0.15);padding-right:22px;">
      <div style="font-size:8.5px;color:#90C8F0;text-transform:uppercase;letter-spacing:1px;margin-bottom:6px;">Variación total</div>
      <div style="font-size:34px;font-weight:800;color:${deltaPct!==null?(deltaPct>=0?"#3BAD8A":"#E74C3C"):"#fff"};line-height:1;">${deltaPct!==null?fmtVar(deltaPct):"—"}</div>
      ${deltaPct!==null?`<div style="font-size:11px;font-weight:700;color:rgba(255,255,255,0.7);margin-top:3px;">de puntaje</div>`:""}
      ${brechaG!==null?`<div style="font-size:10.5px;color:#90C8F0;margin-top:8px;">${brechaG.toFixed(0)}% de brecha cerrada</div>`:""}
    </div>
    <div>${dimBarras}</div>
  </div>

  <!-- KPIs INICIAL / FINAL -->
  <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:12px;">
    <div style="background:#F5F8FB;border:1px solid #E4EBF2;border-top:4px solid ${pColor};border-radius:10px;padding:14px 16px;text-align:center;">
      <div style="font-size:8.5px;font-weight:700;color:#8A9BB0;text-transform:uppercase;letter-spacing:1px;margin-bottom:6px;">Puntaje inicial</div>
      <div style="font-size:26px;font-weight:800;color:${pColor};">${fmtPunt(pgE,2)}</div>
      ${nivelE?`<div style="font-size:11px;font-weight:700;color:${nivelE.color};margin-top:2px;">${nivelE.label}</div>`:""}
    </div>
    <div style="background:#F5F8FB;border:1px solid #E4EBF2;border-top:4px solid #3BAD8A;border-radius:10px;padding:14px 16px;text-align:center;">
      <div style="font-size:8.5px;font-weight:700;color:#8A9BB0;text-transform:uppercase;letter-spacing:1px;margin-bottom:6px;">Puntaje final</div>
      <div style="font-size:26px;font-weight:800;color:#3BAD8A;">${fmtPunt(pgS,2)}</div>
      ${nivelS?`<div style="font-size:11px;font-weight:700;color:${nivelS.color};margin-top:2px;">${nivelS.label}</div>`:""}
    </div>
  </div>

  <!-- CONTENIDO RESTANTE — crece con flex:1 (contenido real) para llenar la hoja A4 completa -->
  <div style="display:flex;flex-direction:column;gap:12px;">

    <!-- TABLA COMPARATIVA -->
    <div style="background:#fff;border:1px solid #E4EBF2;border-radius:10px;overflow:hidden;">
      <table>
        <thead><tr style="background:#EEF3F8;">
          <th style="padding:10px 14px;text-align:left;font-size:9px;color:#8A9BB0;text-transform:uppercase;font-weight:700;letter-spacing:0.5px;">Dimensión</th>
          <th style="padding:10px 14px;text-align:center;font-size:9px;color:#8A9BB0;text-transform:uppercase;font-weight:700;letter-spacing:0.5px;">Inicial</th>
          <th style="padding:10px 14px;text-align:center;font-size:9px;color:#8A9BB0;text-transform:uppercase;font-weight:700;letter-spacing:0.5px;">Final</th>
          <th style="padding:10px 14px;text-align:center;font-size:9px;color:#8A9BB0;text-transform:uppercase;font-weight:700;letter-spacing:0.5px;">Variación</th>
        </tr></thead>
        <tbody>${tablaFilas}</tbody>
      </table>
    </div>

    <!-- EVOLUCIÓN INDICADORES CUANTITATIVOS -->
    <div style="background:#fff;border:1px solid #E4EBF2;border-radius:10px;overflow:hidden;">
      <div style="padding:10px 14px;background:#F5F8FB;font-size:9px;font-weight:700;color:#8A9BB0;text-transform:uppercase;letter-spacing:1px;">Evolución de indicadores cuantitativos</div>
      <table><tbody>${indicadoresFilas}</tbody></table>
    </div>

    <!-- CONCLUSIÓN -->
    <div style="background:${pColor}12;border:1px solid ${pColor}33;border-radius:10px;padding:14px 16px;">
      <div style="font-size:9px;font-weight:700;color:${pColor};text-transform:uppercase;letter-spacing:1px;margin-bottom:8px;">📝 Conclusión</div>
      <p style="font-size:10.5px;color:#1C2B3A;line-height:1.65;">${conclusion}</p>
    </div>
  </div>

  <!-- PIE -->
  <div style="border-top:1px solid #E4EBF2;padding-top:8px;display:flex;justify-content:space-between;align-items:center;">
    <span style="font-size:8.5px;color:#A0B0C0;">Generado por CIDERE Biobío · Sistema de Diagnóstico de Capacidades</span>
    <span style="font-size:8.5px;color:#A0B0C0;">${fecha}</span>
  </div>

  </body></html>`;
}

function FormDiagnostico({ dims, diagActual, programa, onGuardar, onVolver, mantenimientoActivo, onActividad, onDimsGuardados, miNombre }) {
  const scrollRef = useRef(null);
  // Se decide UNA vez al abrir el formulario: el autoguardado cambia el id del diagnóstico (…_final_new → …_final)
  // y eso no debe convertir un final en curso en un diagnóstico "inicial".
  const [esSalidaNueva] = useState(() => diagActual?.tipo === "salida_nueva" || (diagActual?.id||"").endsWith("_final_new"));
  const verComparativo = !!diagActual?._verComparativo;
  const dFinalRef = diagActual?._dFinal;
  const [pagina, setPagina] = useState(verComparativo ? 7 : 0);
  const [modo, setModo] = useState((esSalidaNueva || (!verComparativo && diagActual?.tipo==="salida")) ? "salida" : verComparativo ? "comparacion" : "entrada");
  const [validErr, setValidErr] = useState([]);
  const [infoGeneral, setInfoGeneral] = useState(diagActual?.infoGeneral||{empresa:"",respondente:"",cargo:"",facturacionTotal:"",consultor:miNombre||"",modalidad:"",observaciones:"",obsEnMentor:false,notaMentor:"",estado:"Pendiente revisión",region:"",comuna:"",pais:"Chile",paginaWeb:"",tieneRedes:"",resumenEmpresa:""});
  const [datosE, setDatosE] = useState(esSalidaNueva ? {} : (diagActual?.datosEntrada||{}));
  const [datosS, setDatosS] = useState(esSalidaNueva ? {} : (dFinalRef?.datosSalida||diagActual?.datosSalida||{}));
  const [indE, setIndE] = useState(esSalidaNueva ? {} : (diagActual?.indicadoresEntrada||{}));
  const [rutEstado, setRutEstado] = useState(null); // null | "buscando" | "encontrado" | "no_encontrado"
  const [empresaEncontrada, setEmpresaEncontrada] = useState(null);
  const [sugerenciasEmpresa, setSugerenciasEmpresa] = useState([]);
  const [buscandoNombre, setBuscandoNombre] = useState(false);

  const aplicarDatosEmpresa = (emp, forzar) => {
    if (!emp) return;
    setInfoGeneral(p => ({
      ...p,
      empresa: forzar ? (emp.nombre || p.empresa) : (p.empresa || emp.nombre || p.empresa),
      comuna: forzar ? (emp.comuna || p.comuna) : (p.comuna || emp.comuna || p.comuna),
      region: forzar
        ? (REGIONES_CHILE.find(o=>o.toLowerCase()===String(emp.region||"").toLowerCase()) || p.region)
        : (p.region || REGIONES_CHILE.find(o=>o.toLowerCase()===String(emp.region||"").toLowerCase()) || p.region),
      pais: forzar ? (emp.pais || p.pais) : ((p.pais && p.pais!=="Chile") ? p.pais : (emp.pais || p.pais)),
      rubro: forzar
        ? (RUBRO_OPCIONES.find(o=>o.toLowerCase()===String(emp.rubro||"").toLowerCase()) || p.rubro)
        : (p.rubro || RUBRO_OPCIONES.find(o=>o.toLowerCase()===String(emp.rubro||"").toLowerCase()) || p.rubro),
      tamano: forzar
        ? (TAMANO_OPCIONES.find(o=>o.toLowerCase()===String(emp.tamano||"").toLowerCase()) || p.tamano)
        : (p.tamano || TAMANO_OPCIONES.find(o=>o.toLowerCase()===String(emp.tamano||"").toLowerCase()) || p.tamano),
      respondente: forzar ? (emp.representante || p.respondente) : (p.respondente || emp.representante || p.respondente),
      facturacionTotal: forzar ? (emp.facturacion_total || p.facturacionTotal) : (p.facturacionTotal || emp.facturacion_total || p.facturacionTotal),
    }));
    if (emp.accidentes_laborales) {
      const dimSost = dims.find(d => d.nombre.toLowerCase().includes("sostenibilidad"));
      if (dimSost) setIndE(prev => ({ ...prev, [dimSost.id]: forzar ? emp.accidentes_laborales : (prev[dimSost.id] || emp.accidentes_laborales) }));
    }
  };
  const [indS, setIndS] = useState(esSalidaNueva ? {} : (dFinalRef?.indicadoresSalida||diagActual?.indicadoresSalida||{}));
  const [evids, setEvids] = useState(diagActual?.evidencias||{});
  const [showModal, setShowModal] = useState(false);
  const [showEditor, setShowEditor] = useState(false);
  const [showPw, setShowPw] = useState(false);
  const [showFicha, setShowFicha] = useState(false);
  const [pwInput, setPwInput] = useState("");

  // Transmitir "qué estoy haciendo" al sistema de presencia mientras este formulario está abierto
  useEffect(() => {
    const empresaTxt = infoGeneral.empresa?.trim() ? `Cargando diagnóstico de ${infoGeneral.empresa.trim()}` : "Cargando un nuevo diagnóstico";
    onActividad?.(empresaTxt);
    return () => { onActividad?.(""); };
  }, [infoGeneral.empresa]);
  const [pwErr, setPwErr] = useState(false);
  const [toast, setToast] = useState(null);

  const datos = modo==="salida"?datosS:datosE;
  const setD  = modo==="salida"?setDatosS:setDatosE;
  const inds  = modo==="salida"?indS:indE;
  const setI  = modo==="salida"?setIndS:setIndE;
  const setR = (pid,v) => {
    setD(p=>({...p,[pid]:v}));
    // Autoguardar borrador
    const baseId = (diagActual?.id||"borrador_"+Date.now()).replace("_final_new","").replace("_final","");
    const borrador = {
      id: modo==="salida" ? baseId+"_final" : baseId,
      tipo: modo==="salida" ? "salida" : "entrada",
      _borrador: true,
      infoGeneral:{...infoGeneral},
      datosEntrada: modo==="entrada" ? {...datos, [pid]:v} : (diagActual?.datosEntrada||{}),
      datosSalida:  modo==="salida"  ? {...datos, [pid]:v} : {},
      indicadoresEntrada: modo==="entrada" ? {...inds} : (diagActual?.indicadoresEntrada||{}),
      indicadoresSalida:  modo==="salida"  ? {...inds} : {},
      evidencias:{...evids},
      fechaInicial: diagActual?.fechaInicial||new Date().toISOString(),
      fechaFinal: modo==="salida" ? null : null,
      fechaGuardado: new Date().toISOString()
    };
    onGuardar(borrador);
  };
  const setInd = (did,v) => setI(p=>({...p,[did]:v}));
  const setEv  = (pid,t) => setEvids(p=>({...p,[pid]:t}));

  // Una pregunta de opción múltiple cuenta como respondida solo si tiene texto (y "Otra:" no está vacía)
  const respondida = (p, v) => p.tipo==="opcion_multiple"
    ? (typeof v==="string" && v.trim()!=="" && v.trim().replace(/\s+/g," ")!=="Otra:")
    : v!==undefined;
  const pResp = (dimId) => { const d=dims.find(x=>x.id===dimId); return d.preguntas.filter(p=>respondida(p,datos[p.id])).length; };
  const totR  = dims.reduce((a,d)=>a+pResp(d.id),0);
  const totP  = dims.reduce((a,d)=>a+d.preguntas.length,0);
  const dim   = pagina>0&&pagina<=dims.length?dims[pagina-1]:null;

  const navTo = (destino, validar=false) => {
    if (validar && dim) {
      const faltantes = dim.preguntas
        .filter(p => p.obligatoria !== false && !respondida(p, datos[p.id]))
        .map(p => p.id);
      if (faltantes.length > 0) {
        setValidErr(faltantes);
        setTimeout(()=>{ if(scrollRef.current) scrollRef.current.scrollTop=0; },10);
        return;
      }
    }
    setValidErr([]);
    // Auto-guardar como borrador al llegar a resultados.
    // NUNCA sobre un diagnóstico ya publicado: abrir uno guardado y cambiar respuestas no debe pisarlo
    // hasta que la persona presione "Guardar". (Un diagnóstico FINAL nuevo sí se autoguarda: tiene id propio.)
    const editandoPublicado = !esSalidaNueva && !!diagActual && !diagActual._borrador && !!diagActual.fechaGuardado;
    if (destino === 7 && !editandoPublicado) {
      const baseId = (diagActual?.id||"borrador_"+Date.now()).replace("_final_new","").replace("_final","");
      const autoRec = {
        id: modo==="salida" ? baseId+"_final" : baseId,
        tipo: modo==="salida" ? "salida" : "entrada",
        _borrador: true,
        infoGeneral:{...infoGeneral},
        datosEntrada: modo==="entrada" ? {...datos} : (diagActual?.datosEntrada||{}),
        datosSalida:  modo==="salida"  ? {...datos} : {},
        indicadoresEntrada: modo==="entrada" ? {...inds} : (diagActual?.indicadoresEntrada||{}),
        indicadoresSalida:  modo==="salida"  ? {...inds} : {},
        evidencias:{...evids},
        fechaInicial: diagActual?.fechaInicial||new Date().toISOString(),
        fechaFinal: null,
        fechaGuardado: new Date().toISOString()
      };
      onGuardar(autoRec);
    }
    setPagina(destino);
    setTimeout(()=>{ if(scrollRef.current) scrollRef.current.scrollTop=0; },10);
  };

  // Al cambiar de página (cualquier vía), volver arriba: el contenedor del formulario y sus contenedores padre
  useEffect(()=>{
    const subir = () => {
      let el = scrollRef.current;
      while (el) { if (el.scrollTop) el.scrollTop = 0; el = el.parentElement; }
      if (scrollRef.current) scrollRef.current.scrollTo?.({ top:0 });
      window.scrollTo?.(0,0);
    };
    subir(); const t = setTimeout(subir, 60);
    return ()=>clearTimeout(t);
  },[pagina]);

  const showT = (msg,c=C.verde) => { setToast({msg,c}); setTimeout(()=>setToast(null),3000); };

  // tieneInicial = el diagActual ya tiene un diagnóstico inicial guardado Y no es uno nuevo de salida
  // tieneInicial = true solo cuando es explícitamente un diagnóstico FINAL nuevo
  // Si es un diagnóstico inicial ya guardado que se está editando → NO es tieneInicial
  const tieneInicial = esSalidaNueva || diagActual?.tipo === "salida";
  const esActualizacion = !esSalidaNueva && diagActual?.tipo === "entrada" && diagActual?.fechaGuardado && !diagActual?._borrador;
  const guardar = (tipo) => {
    const baseId = (diagActual?.id||Date.now().toString()).replace("_final_new","").replace("_final","");
    const respuestasActuales = modo==="salida" ? datosS : datosE;
    const indicadoresActuales = modo==="salida" ? indS : indE;
    const rec = {
      id: tipo==="salida" ? baseId+"_final" : baseId,
      tipo,
      _borrador: false, // ← quitar flag borrador al guardar definitivamente
      infoGeneral:{...infoGeneral},
      datosEntrada: tipo==="entrada" ? {...respuestasActuales} : (diagActual?.datosEntrada||{}),
      datosSalida:  tipo==="salida"  ? {...respuestasActuales} : {},
      indicadoresEntrada: tipo==="entrada" ? {...indicadoresActuales} : (diagActual?.indicadoresEntrada||{}),
      indicadoresSalida:  tipo==="salida"  ? {...indicadoresActuales} : {},
      evidencias:{...evids},
      fechaInicial: tipo==="entrada" ? new Date().toISOString() : (diagActual?.fechaInicial||new Date().toISOString()),
      fechaFinal:   tipo==="salida"  ? new Date().toISOString() : null,
      fechaGuardado: new Date().toISOString()
    };
    onGuardar(rec); setShowModal(false); showT("✓ Diagnóstico guardado");

    // Mantiene la Base de Empresas al día: si el diagnóstico tiene RUT, sincroniza sus datos
    // (solo los campos con valor — nunca borra algo que ya estuviera en la base).
    if (infoGeneral.rut?.trim()) {
      const payload = {
        rut: infoGeneral.rut,
        nombre: infoGeneral.empresa || undefined,
        pais: infoGeneral.pais || undefined,
        region: infoGeneral.region || undefined,
        comuna: infoGeneral.comuna || undefined,
        rubro: infoGeneral.rubro || undefined,
        tamano: infoGeneral.tamano || undefined,
        representante: infoGeneral.respondente || undefined,
        facturacion_total: infoGeneral.facturacionTotal || undefined,
      };
      const dimSost = dims.find(d => d.nombre.toLowerCase().includes("sostenibilidad"));
      if (dimSost && rec.indicadoresEntrada?.[dimSost.id]) payload.accidentes_laborales = rec.indicadoresEntrada[dimSost.id];
      Object.keys(payload).forEach(k => payload[k]===undefined && delete payload[k]);
      sbGuardarEmpresa(payload, programa.configId||programa.id); // en segundo plano, no bloquea el guardado del diagnóstico
    }
  };

  const pgE = pglobal(dims,datosE); const pgS = pglobal(dims,datosS);

  if (dims.length === 0) {
    return (
      <div style={{ flex:1, display:"flex", alignItems:"center", justifyContent:"center", padding:40 }}>
        <div style={{ textAlign:"center", maxWidth:420 }}>
          <div style={{ fontSize:40, marginBottom:14 }}>⚙️</div>
          <div style={{ fontSize:16, fontWeight:700, color:C.oscuro, marginBottom:8 }}>Este programa aún no tiene dimensiones configuradas</div>
          <p style={{ fontSize:13, color:C.gris, marginBottom:20 }}>Un administrador debe crear las dimensiones y preguntas desde el Editor de Contenido antes de poder evaluar empresas en este programa.</p>
          <button onClick={onVolver} style={{ padding:"10px 22px", background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:8, color:C.gris, fontSize:13, fontWeight:700, cursor:"pointer" }}>← Volver</button>
        </div>
      </div>
    );
  }

  return (
    <div style={{ display:"flex", flex:1, minHeight:0 }}>
      {toast && <div style={{ position:"fixed", bottom:24, right:24, background:toast.c, color:"#fff", padding:"12px 20px", borderRadius:8, fontSize:13, fontWeight:700, zIndex:700, boxShadow:"0 4px 20px rgba(0,0,0,0.2)" }}>{toast.msg}</div>}
      {showPw && (
        <Modal onClose={()=>setShowPw(false)} width={360}>
          <div style={{ textAlign:"center", marginBottom:20 }}><div style={{ fontSize:32 }}>🔒</div><div style={{ fontSize:17, fontWeight:700, color:C.oscuro }}>Acceso al Editor</div></div>
          <input type="password" value={pwInput} onChange={e=>{setPwInput(e.target.value);setPwErr(false);}} onKeyDown={e=>{ if(e.key==="Enter"){if(pwInput==="Cidere123"){setShowPw(false);setShowEditor(true);setPwInput("");}else{setPwErr(true);setPwInput("");}}} } placeholder="Contraseña"
            style={{ width:"100%", padding:"11px 14px", border:`2px solid ${pwErr?"#E74C3C":C.borde}`, borderRadius:8, fontSize:14, outline:"none", boxSizing:"border-box", background:C.fondo, color:C.oscuro, marginBottom:pwErr?4:14 }}/>
          {pwErr && <p style={{ color:"#E74C3C", fontSize:12, margin:"0 0 12px 0" }}>Contraseña incorrecta</p>}
          <div style={{ display:"flex", gap:8 }}>
            <button onClick={()=>setShowPw(false)} style={{ flex:1, padding:"10px", border:`1px solid ${C.borde}`, borderRadius:8, background:"transparent", color:C.gris, cursor:"pointer" }}>Cancelar</button>
            <button onClick={()=>{ if(pwInput==="Cidere123"){setShowPw(false);setShowEditor(true);setPwInput("");}else{setPwErr(true);setPwInput("");} }} style={{ flex:2, padding:"10px", background:`linear-gradient(135deg,${C.verde},${C.azul})`, border:"none", borderRadius:8, color:"#fff", fontWeight:700, cursor:"pointer" }}>Ingresar</button>
          </div>
        </Modal>
      )}
      {showModal && <ModalGuardar infoGeneral={infoGeneral} tieneInicial={tieneInicial} esActualizacion={esActualizacion} onGuardar={guardar} onCerrar={()=>setShowModal(false)}/>}
      {showFicha && <FichaDiagnostico dims={dims} infoGeneral={infoGeneral}
        datosE={esSalidaNueva ? {} : datosE}
        datosS={esSalidaNueva ? datosE : datosS}
        indE={esSalidaNueva ? {} : indE}
        indS={esSalidaNueva ? indE : indS}
        programa={programa} modo={esSalidaNueva?"salida":"entrada"} diagActual={diagActual} onCerrar={()=>setShowFicha(false)}/>}
      {showEditor && <EditorContenido dims={dims} programaId={programa.configId || programa.id} onSave={async ()=>{ setShowEditor(false); showT("✓ Cambios guardados"); await onDimsGuardados?.(); }} onClose={()=>setShowEditor(false)}/>}

      {/* SIDEBAR */}
      <div style={{ width:205, background:C.blanco, borderRight:`1px solid ${C.borde}`, display:"flex", flexDirection:"column", flexShrink:0, overflowY:"auto" }}>
        {/* Info programa */}
        <div style={{ padding:"14px 16px", borderBottom:`1px solid ${C.borde}` }}>
          <div style={{ fontSize:10, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:2 }}>Programa</div>
          <div style={{ fontSize:13, fontWeight:700, color:C.oscuro }}>{programa.nombre}</div>
        </div>
        {/* Progreso */}
        <div style={{ padding:"10px 16px", borderBottom:`1px solid ${C.borde}` }}>
          <div style={{ display:"flex", justifyContent:"space-between", fontSize:10, color:C.gris, marginBottom:4 }}><span>Progreso</span><span>{totR}/{totP}</span></div>
          <div style={{ height:4, background:C.fondo, borderRadius:2, overflow:"hidden" }}>
            <div style={{ width:`${(totR/totP)*100}%`, height:"100%", background:`linear-gradient(90deg,${C.verde},${C.azul})`, transition:"width 0.3s" }}/>
          </div>
        </div>
        {/* Modo */}
        <div style={{ padding:"10px 12px", borderBottom:`1px solid ${C.borde}` }}>
          {[{k:"entrada",l:"📋 Base"},{k:"salida",l:"📊 Final"},{k:"comparacion",l:"📈 Brecha"}].map(m=>(
            <button key={m.k} onClick={()=>{setModo(m.k);if(m.k==="comparacion")navTo(7);}} style={{ display:"block", width:"100%", padding:"7px 10px", borderRadius:6, border:"none", cursor:"pointer", fontSize:11, fontWeight:700, textAlign:"left", marginBottom:3, background:modo===m.k?`linear-gradient(135deg,${C.verde},${C.azul})`:"transparent", color:modo===m.k?"#fff":C.gris }}>{m.l}</button>
          ))}
        </div>
        {/* Nav */}
        <div onClick={()=>navTo(0)} style={{ padding:"9px 16px", cursor:"pointer", borderLeft:`3px solid ${pagina===0?C.azul:"transparent"}`, background:pagina===0?`${C.azul}08`:"transparent" }}>
          <span style={{ fontSize:11, fontWeight:600, color:pagina===0?C.azul:C.gris }}>✦ Info General</span>
        </div>
        {dims.map((d,i)=>{
          const resp=pResp(d.id);
          const prom=(()=>{const v=d.preguntas.filter(p=>p.cuentaParaPuntaje!==false).map(p=>datos[p.id]).filter(x=>typeof x==="number");return v.length?v.reduce((a,b)=>a+b,0)/v.length:null;})();
          return (
            <div key={d.id} onClick={()=>navTo(i+1)} style={{ padding:"9px 16px", cursor:"pointer", borderLeft:`3px solid ${pagina===i+1?d.acento:"transparent"}`, background:pagina===i+1?`${d.acento}08`:"transparent" }}>
              <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between" }}>
                <span style={{ fontSize:11, fontWeight:600, color:pagina===i+1?d.acento:C.gris }}>D{d.id}. {d.nombre}</span>
                {prom!==null&&<span style={{ fontSize:10, fontWeight:700, color:getNivel(prom).color, background:`${getNivel(prom).color}15`, padding:"1px 5px", borderRadius:4 }}>{prom.toFixed(1)}</span>}
              </div>
              <div style={{ marginTop:3, height:2, background:C.borde, borderRadius:1, overflow:"hidden" }}>
                <div style={{ width:`${(resp/d.preguntas.length)*100}%`, height:"100%", background:d.acento }}/>
              </div>
            </div>
          );
        })}
        <div onClick={()=>navTo(7)} style={{ padding:"9px 16px", cursor:"pointer", borderLeft:`3px solid ${pagina===7?C.verde:"transparent"}`, background:pagina===7?`${C.verde}08`:"transparent", borderTop:`1px solid ${C.borde}`, marginTop:"auto" }}>
          <span style={{ fontSize:11, fontWeight:700, color:pagina===7?C.verde:C.gris }}>◈ Resultados</span>
        </div>
      </div>

      {/* CONTENIDO */}
      <div ref={scrollRef} style={{ flex:1, overflowY:"auto", padding:28 }}>
        {/* INFO GENERAL */}
        {pagina===0 && (
          <div style={{ maxWidth:620 }}>
            <p style={{ fontSize:11, color:C.gris, letterSpacing:2, textTransform:"uppercase", marginBottom:4 }}>Paso 1 de {dims.length+1}</p>
            <h1 style={{ fontSize:24, fontWeight:800, color:C.oscuro, margin:"0 0 22px 0" }}>Información del Proveedor</h1>
            <div style={{ display:"flex", flexDirection:"column", gap:13 }}>
              {/* Logo de la empresa proveedor */}
              <div style={{ background:C.fondo, border:`1px solid ${C.borde}`, borderRadius:10, padding:16 }}>
                <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:8 }}>Logo de la empresa (opcional)</label>
                <div style={{ display:"flex", alignItems:"center", gap:12 }}>
                  {infoGeneral.logoEmpresa && <img src={infoGeneral.logoEmpresa} alt="logo" style={{ height:40, objectFit:"contain", background:"repeating-conic-gradient(#d0d0d0 0% 25%,#fff 0% 50%) 0 0/10px 10px", borderRadius:6, padding:"3px 8px", border:`1px solid ${C.borde}` }}/>}
                  <label style={{ padding:"8px 16px", border:`1px dashed ${C.borde}`, borderRadius:8, background:C.blanco, color:C.gris, fontSize:12, cursor:"pointer" }}>
                    {infoGeneral.logoEmpresa ? "✓ Cambiar logo" : "📎 Subir logo"}
                    <input type="file" accept="image/*" style={{ display:"none" }} onChange={e=>{
                      const f=e.target.files[0]; if(!f) return;
                      const r=new FileReader();
                      r.onload=ev=>{
                        const img=new Image();
                        img.onload=()=>{
                          const canvas=document.createElement("canvas");
                          canvas.width=img.width; canvas.height=img.height;
                          const ctx=canvas.getContext("2d");
                          ctx.drawImage(img,0,0);
                          const raw=ctx.getImageData(0,0,canvas.width,canvas.height);
                          const d=raw.data;
                          const bgR=d[0],bgG=d[1],bgB=d[2];
                          const tol=30;
                          for(let i=0;i<d.length;i+=4){
                            const dr=Math.abs(d[i]-bgR),dg=Math.abs(d[i+1]-bgG),db=Math.abs(d[i+2]-bgB);
                            if((dr<tol&&dg<tol&&db<tol)||(d[i]>220&&d[i+1]>220&&d[i+2]>220)){d[i+3]=0;}
                          }
                          ctx.putImageData(raw,0,0);
                          setInfoGeneral(p=>({...p,logoEmpresa:canvas.toDataURL("image/png")}));
                        };
                        img.src=ev.target.result;
                      };
                      r.readAsDataURL(f);
                    }}/>
                  </label>
                  {infoGeneral.logoEmpresa && <button onClick={()=>setInfoGeneral(p=>({...p,logoEmpresa:""}))} style={{ fontSize:11, color:"#E74C3C", background:"none", border:"none", cursor:"pointer" }}>✕ Quitar</button>}
                </div>
              </div>

              <div>
                <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>RUT de la empresa</label>
                <input value={infoGeneral.rut||""} onChange={e=>{setInfoGeneral(p=>({...p,rut:e.target.value})); setRutEstado(null); setEmpresaEncontrada(null);}}
                  onBlur={async ()=>{
                    const rut = (infoGeneral.rut||"").trim();
                    if (!rut) { setRutEstado(null); return; }
                    setRutEstado("buscando");
                    const emp = await sbGetEmpresaPorRut(rut, programa.configId||programa.id);
                    if (!emp) { setRutEstado("no_encontrado"); setEmpresaEncontrada(null); return; }
                    aplicarDatosEmpresa(emp, false);
                    setEmpresaEncontrada(emp);
                    setRutEstado("encontrado");
                  }}
                  placeholder="Ej: 76.543.210-K"
                  style={{ width:"100%", padding:"10px 14px", background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:8, color:C.oscuro, fontSize:14, outline:"none", boxSizing:"border-box" }}/>
                {rutEstado==="buscando" && <div style={{ fontSize:11, color:C.gris, marginTop:4 }}>Buscando en la base de empresas…</div>}
                {rutEstado==="encontrado" && (
                  <div style={{ marginTop:4 }}>
                    <div style={{ fontSize:11, color:C.verde }}>✓ Empresa encontrada en la base. Se completaron solo los campos que estaban vacíos (no se pisó nada ya escrito).</div>
                    <button type="button" onClick={()=>aplicarDatosEmpresa(empresaEncontrada, true)} style={{ marginTop:5, padding:"4px 10px", background:"transparent", border:`1px solid ${C.azul}`, borderRadius:6, color:C.azul, fontSize:11, fontWeight:700, cursor:"pointer" }}>🔄 Reemplazar TODOS los campos con los datos de la base</button>
                  </div>
                )}
                {rutEstado==="no_encontrado" && <div style={{ fontSize:11, color:C.grisCl, marginTop:4 }}>No se encontró este RUT en la base — completa los datos manualmente.</div>}
              </div>

              {[{k:"empresa",l:"Nombre de la empresa *",ph:"Razón social o nombre comercial"},{k:"respondente",l:"Respondente",ph:"Nombre completo"},{k:"cargo",l:"Cargo",ph:"Ej: Gerente General, Dueño"},{k:"rubro",l:"Macrocategoría"},{k:"tamano",l:"Tamaño de la empresa"},{k:"region",l:"Región"},{k:"comuna",l:"Comuna",ph:"Ej: Concepción, Coronel…"},{k:"pais",l:"País",ph:"Chile"},{k:"facturacionTotal",l:"Facturación total 2025 (MM$)",ph:"Ej: 120"}].map(f=>(
                <div key={f.k}>
                  <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>{f.l}</label>
                  {(f.k==="rubro"||f.k==="tamano"||f.k==="region") ? (
                    <select value={infoGeneral[f.k]||""} onChange={e=>setInfoGeneral(p=>({...p,[f.k]:e.target.value}))}
                      style={{ width:"100%", padding:"10px 14px", background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:8, color:infoGeneral[f.k]?C.oscuro:C.grisCl, fontSize:14, outline:"none", boxSizing:"border-box", cursor:"pointer" }}>
                      <option value="">Selecciona una opción…</option>
                      {(f.k==="rubro" ? RUBRO_OPCIONES : f.k==="tamano" ? TAMANO_OPCIONES : REGIONES_CHILE).map(op=><option key={op} value={op}>{op}</option>)}
                    </select>
                  ) : f.k==="empresa" ? (
                    <>
                      <input value={infoGeneral.empresa||""} onChange={e=>{setInfoGeneral(p=>({...p,empresa:e.target.value})); setSugerenciasEmpresa([]);}}
                        onBlur={async ()=>{
                          if (infoGeneral.rut?.trim()) return; // ya tiene RUT vinculado, no hace falta sugerir
                          const nombre = (infoGeneral.empresa||"").trim();
                          if (nombre.length < 3) { setSugerenciasEmpresa([]); return; }
                          setBuscandoNombre(true);
                          const resultados = await sbBuscarEmpresasPorNombre(nombre, programa.configId||programa.id);
                          setBuscandoNombre(false);
                          setSugerenciasEmpresa(resultados);
                        }}
                        placeholder={f.ph}
                        style={{ width:"100%", padding:"10px 14px", background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:8, color:C.oscuro, fontSize:14, outline:"none", boxSizing:"border-box" }}/>
                      {buscandoNombre && <div style={{ fontSize:11, color:C.gris, marginTop:4 }}>Buscando coincidencias por nombre…</div>}
                      {sugerenciasEmpresa.length > 0 && (
                        <div style={{ marginTop:6, background:"#F5FAFF", border:`1px solid ${C.azul}55`, borderRadius:8, padding:10 }}>
                          <div style={{ fontSize:11, color:C.azul, fontWeight:700, marginBottom:6 }}>¿Es alguna de estas empresas de la base?</div>
                          {sugerenciasEmpresa.map(emp => (
                            <button key={emp.rut} type="button" onClick={()=>{
                              setInfoGeneral(p=>({...p, rut:emp.rut}));
                              aplicarDatosEmpresa(emp, true);
                              setSugerenciasEmpresa([]);
                            }} style={{ display:"block", width:"100%", textAlign:"left", padding:"6px 8px", background:"transparent", border:"none", borderTop:`1px solid ${C.azul}22`, color:C.oscuro, fontSize:12.5, cursor:"pointer" }}>
                              <strong>{emp.nombre}</strong> — RUT {emp.rut}{emp.comuna?` · ${emp.comuna}`:""}
                            </button>
                          ))}
                          <button type="button" onClick={()=>setSugerenciasEmpresa([])} style={{ marginTop:4, padding:"4px 8px", background:"transparent", border:"none", color:C.grisCl, fontSize:11, cursor:"pointer" }}>Ninguna, es una empresa nueva</button>
                        </div>
                      )}
                    </>
                  ) : (
                    <input value={infoGeneral[f.k]||""} onChange={e=>setInfoGeneral(p=>({...p,[f.k]:e.target.value}))} placeholder={f.ph}
                      style={{ width:"100%", padding:"10px 14px", background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:8, color:C.oscuro, fontSize:14, outline:"none", boxSizing:"border-box" }}/>
                  )}
                </div>
              ))}

              <div style={{ gridColumn:"1 / -1", borderTop:`1px solid ${C.borde}`, paddingTop:16, marginTop:4 }}>
                <div style={{ fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:10 }}>Resumen de la empresa (para el mentor)</div>
                <div style={{ display:"grid", gridTemplateColumns:"2fr 1fr", gap:12, marginBottom:12 }}>
                  <div>
                    <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>Página web</label>
                    <input value={infoGeneral.paginaWeb||""} onChange={e=>setInfoGeneral(p=>({...p,paginaWeb:e.target.value}))} placeholder="Ej: www.empresa.cl (deja vacío si no tiene)"
                      style={{ width:"100%", padding:"10px 14px", background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:8, color:C.oscuro, fontSize:14, outline:"none", boxSizing:"border-box" }}/>
                  </div>
                  <div>
                    <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>¿Redes sociales activas?</label>
                    <select value={infoGeneral.tieneRedes||""} onChange={e=>setInfoGeneral(p=>({...p,tieneRedes:e.target.value}))}
                      style={{ width:"100%", padding:"10px 14px", background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:8, color:infoGeneral.tieneRedes?C.oscuro:C.grisCl, fontSize:14, outline:"none", boxSizing:"border-box", cursor:"pointer" }}>
                      <option value="">Selecciona…</option>
                      <option value="Sí">Sí</option>
                      <option value="No">No</option>
                    </select>
                  </div>
                </div>
                <div>
                  <label style={{ display:"block", fontSize:11, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>Resumen breve de la empresa</label>
                  <textarea value={infoGeneral.resumenEmpresa||""} onChange={e=>setInfoGeneral(p=>({...p,resumenEmpresa:e.target.value}))} rows={3}
                    placeholder="Ej: Empresa familiar de 15 años, provee mantención mecánica a plantas industriales. Equipo de 8 personas, sin presencia digital activa..."
                    style={{ width:"100%", padding:"10px 14px", background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:8, color:C.oscuro, fontSize:14, outline:"none", boxSizing:"border-box", resize:"vertical", fontFamily:"inherit" }}/>
                </div>
              </div>

              {(() => {
                const nombreNorm = (infoGeneral.empresa||"").trim().toLowerCase();
                if (!nombreNorm) return null;
                const coincidencias = (programa.diagnosticos||[]).filter(d =>
                  d.tipo==="entrada" && d.id!==diagActual?.id && (d.infoGeneral?.empresa||"").trim().toLowerCase()===nombreNorm
                );
                if (coincidencias.length === 0) return null;
                return (
                  <div style={{ background:"#FFF8EC", border:"1.5px solid #E8A020", borderRadius:10, padding:14 }}>
                    <p style={{ fontSize:12.5, color:"#A07820", fontWeight:700, margin:"0 0 6px 0" }}>⚠ Ya existe {coincidencias.length>1?`${coincidencias.length} diagnósticos`:"un diagnóstico"} para "{infoGeneral.empresa}" en este programa</p>
                    {coincidencias.map((d,i)=>(
                      <div key={i} style={{ fontSize:12, color:"#8A6414", marginBottom:3 }}>
                        · Guardado {d.fechaGuardado?new Date(d.fechaGuardado).toLocaleDateString("es-CL",{day:"2-digit",month:"long",year:"numeric",hour:"2-digit",minute:"2-digit"}):"—"}
                        {d._borrador?" (borrador sin confirmar)":""} · Respondente: {d.infoGeneral?.respondente||"—"}
                      </div>
                    ))}
                    <p style={{ fontSize:11.5, color:"#A07820", margin:"6px 0 0 0" }}>Confirma con el equipo si esto es una carga en curso (por partes) o un duplicado antes de continuar.</p>
                  </div>
                );
              })()}
              <div style={{ background:`${C.azul}08`, border:`1px solid ${C.azul}22`, borderRadius:10, padding:16 }}>
                <p style={{ fontSize:12, color:C.azul, fontWeight:600, margin:"0 0 8px 0" }}>ℹ️ Acceso a información financiera</p>
                <div style={{ display:"flex", gap:8 }}>
                  {["Sí","Parcialmente","No"].map(op=>(
                    <button key={op} onClick={()=>setInfoGeneral(p=>({...p,accesoFinanciero:op}))} style={{ padding:"7px 14px", borderRadius:6, border:`1px solid ${infoGeneral.accesoFinanciero===op?C.azul:C.borde}`, background:infoGeneral.accesoFinanciero===op?`${C.azul}15`:"transparent", color:infoGeneral.accesoFinanciero===op?C.azul:C.gris, cursor:"pointer", fontSize:13, fontWeight:600 }}>{op}</button>
                  ))}
                </div>
              </div>
            </div>
              {/* REGISTRO INTERNO */}
              <div style={{ background:"#FFFBF0", border:"2px solid #F0C040", borderRadius:12, padding:20, marginTop:6 }}>
                <div style={{ display:"flex", alignItems:"center", gap:8, marginBottom:14 }}>
                  <span style={{ fontSize:16 }}>🔒</span>
                  <div>
                    <div style={{ fontSize:13, fontWeight:700, color:"#7A5C00" }}>Registro Interno CIDERE</div>
                    <div style={{ fontSize:11, color:"#A07820" }}>Esta información NO aparece en la ficha del proveedor</div>
                  </div>
                </div>
                <div style={{ display:"flex", flexDirection:"column", gap:12 }}>
                  <div>
                    <label style={{ display:"block", fontSize:11, fontWeight:700, color:"#7A5C00", textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>Consultor/a que aplica *</label>
                    <input value={infoGeneral.consultor||""} onChange={e=>setInfoGeneral(p=>({...p,consultor:e.target.value}))} placeholder="Nombre del consultor/a CIDERE"
                      style={{ width:"100%", padding:"10px 14px", background:C.blanco, border:"1px solid #E0C060", borderRadius:8, color:C.oscuro, fontSize:14, outline:"none", boxSizing:"border-box" }}/>
                  </div>
                  <div>
                    <label style={{ display:"block", fontSize:11, fontWeight:700, color:"#7A5C00", textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>Modalidad de aplicación</label>
                    <div style={{ display:"flex", gap:8, flexWrap:"wrap" }}>
                      {["Presencial","Videollamada","Autoadministrada"].map(op=>(
                        <button key={op} onClick={()=>setInfoGeneral(p=>({...p,modalidad:op}))} style={{ padding:"8px 16px", borderRadius:7, border:`2px solid ${infoGeneral.modalidad===op?"#E0A020":"#E0C060"}`, background:infoGeneral.modalidad===op?"#FFF0C0":"transparent", color:infoGeneral.modalidad===op?"#7A5C00":"#A07820", cursor:"pointer", fontSize:13, fontWeight:infoGeneral.modalidad===op?700:400 }}>{op}</button>
                      ))}
                    </div>
                  </div>
                  <div>
                    <label style={{ display:"block", fontSize:11, fontWeight:700, color:"#7A5C00", textTransform:"uppercase", letterSpacing:1, marginBottom:5 }}>Observaciones internas</label>
                    <textarea value={infoGeneral.observaciones||""} onChange={e=>setInfoGeneral(p=>({...p,observaciones:e.target.value}))} placeholder="Ej: Empresa en proceso de cambio de dueño. Respondente no maneja bien las finanzas. Buena disposición al programa..." rows={3}
                      style={{ width:"100%", padding:"10px 14px", background:C.blanco, border:"1px solid #E0C060", borderRadius:8, color:C.oscuro, fontSize:13, outline:"none", resize:"vertical", fontFamily:"inherit", boxSizing:"border-box" }}/>
                  </div>
                </div>
              </div>

            <button onClick={()=>navTo(1)} style={{ marginTop:26, padding:"12px 30px", background:`linear-gradient(135deg,${C.verde},${C.azul})`, border:"none", borderRadius:10, color:"#fff", fontSize:14, fontWeight:700, cursor:"pointer" }}>Iniciar Diagnóstico →</button>
          </div>
        )}

        {/* DIMENSIÓN */}
        {dim && modo!=="comparacion" && (
          <div style={{ maxWidth:680 }}>
            <p style={{ fontSize:11, color:C.gris, letterSpacing:2, textTransform:"uppercase", marginBottom:4 }}>Dimensión {dim.id} de {dims.length}</p>
            <h1 style={{ fontSize:22, fontWeight:800, color:C.oscuro, margin:"0 0 4px 0" }}>{dim.nombre}</h1>
            <p style={{ color:C.gris, fontSize:13, lineHeight:1.6, margin:"0 0 12px 0" }}>{dim.objetivo}</p>
            <div style={{ background:modo==="salida"?`${C.verde}10`:`${C.azul}10`, border:`1px solid ${modo==="salida"?C.verde:C.azul}33`, borderRadius:7, padding:"8px 14px", fontSize:12, color:modo==="salida"?C.verde:C.azul, fontWeight:600, marginBottom:validErr.length>0?12:20 }}>
              {modo==="salida"?"📊 Evaluación FINAL — estado actual tras el programa":"📋 Evaluación BASE — línea base antes del programa"}
            </div>
            {validErr.length>0 && (
              <div style={{ background:"#FFF3F3", border:"2px solid #E74C3C", borderRadius:9, padding:"12px 16px", marginBottom:18, display:"flex", alignItems:"center", gap:10 }}>
                <span style={{ fontSize:20 }}>⚠️</span>
                <div>
                  <div style={{ fontSize:13, fontWeight:700, color:"#C0392B" }}>Debes responder las preguntas obligatorias antes de continuar</div>
                  <div style={{ fontSize:12, color:"#E74C3C", marginTop:2 }}>{validErr.length} pregunta{validErr.length!==1?"s":""} sin responder marcada{validErr.length!==1?"s":""} en rojo</div>
                </div>
              </div>
            )}
            {dim.preguntas.map((p,idx)=>{
              return (
                <div key={p.id} style={{ background:validErr.includes(p.id)?"#FFF8F8":C.blanco, border:`1px solid ${validErr.includes(p.id)?"#E74C3C":C.borde}`, borderRadius:12, padding:20, marginBottom:14, boxShadow:validErr.includes(p.id)?"0 0 0 3px #E74C3C22":"0 1px 6px rgba(0,0,0,0.05)" }}>
                  <div style={{ display:"flex", alignItems:"center", gap:8, marginBottom:6 }}>
                    <span style={{ fontSize:10, fontWeight:700, color:C.gris, textTransform:"uppercase", letterSpacing:1 }}>{p.criterio}</span>
                    {p.obligatoria!==false&&<span style={{ fontSize:10, background:`${C.azul}12`, color:C.azul, borderRadius:4, padding:"1px 6px", fontWeight:700 }}>Obligatoria</span>}
                  </div>
                  <p style={{ fontSize:14, color:C.oscuro, lineHeight:1.6, margin:"0 0 14px 0" }}><strong style={{ color:dim.acento }}>P{idx+1}. </strong>{p.texto}</p>
                  {(p.tipo==="opcion_multiple") ? (
                    <div style={{ display:"flex", flexDirection:"column", gap:7 }}>
                      {(p.opciones||[]).map((op,oi)=>{
                        const esOtra = String(op??"").trim().replace(/:$/,"").toLowerCase()==="otra";
                        const valorActual = typeof datos[p.id]==="string" ? datos[p.id] : "";
                        const sel = esOtra ? valorActual.startsWith("Otra:") : valorActual===op;
                        return (
                          <div key={oi}>
                            <div onClick={()=>{ if(esOtra){ setR(p.id, valorActual.startsWith("Otra:")?valorActual:"Otra: "); } else { setR(p.id, op); } }}
                              style={{ display:"flex", alignItems:"center", gap:12, padding:"10px 14px", borderRadius:8, cursor:"pointer", border:`2px solid ${sel?dim.acento:C.borde}`, background:sel?`${dim.acento}10`:"#FAFBFC" }}>
                              <div style={{ width:20,height:20,borderRadius:"50%",flexShrink:0,border:`2px solid ${sel?dim.acento:C.borde}`,background:sel?dim.acento:"transparent" }}/>
                              <span style={{ fontSize:13,color:sel?C.oscuro:C.gris }}>{String(op??"")}</span>
                            </div>
                            {esOtra && sel && (
                              <input value={valorActual.replace(/^Otra:\s*/,"")} onChange={e=>setR(p.id,"Otra: "+e.target.value)} placeholder="Especifica…" autoFocus
                                style={{ width:"100%",marginTop:6,padding:"8px 12px",background:C.fondo,border:`1px solid ${C.borde}`,borderRadius:7,color:C.oscuro,fontSize:13,outline:"none",boxSizing:"border-box" }}/>
                            )}
                          </div>
                        );
                      })}
                    </div>
                  ) : (
                  <div style={{ display:"flex", flexDirection:"column", gap:7 }}>
                    {(p.niveles||[]).map((nivel,ni)=>{
                      const val=ni+1; const sel=datos[p.id]===val; const nc=NV_CFG[ni]||NV_CFG[4];
                      return (
                        <div key={ni} onClick={()=>setR(p.id,val)} style={{ display:"flex", alignItems:"flex-start", gap:12, padding:"10px 14px", borderRadius:8, cursor:"pointer", border:`2px solid ${sel?nc.color:C.borde}`, background:sel?`${nc.color}10`:"#FAFBFC", transition:"all 0.12s" }}>
                          <div style={{ width:26,height:26,borderRadius:"50%",flexShrink:0,border:`2px solid ${sel?nc.color:C.borde}`,background:sel?nc.color:"transparent",display:"flex",alignItems:"center",justifyContent:"center",fontSize:11,fontWeight:700,color:sel?"#fff":C.gris }}>{val}</div>
                          <div style={{ flex:1 }}>
                            <span style={{ fontSize:11,fontWeight:700,color:sel?nc.color:C.grisCl,textTransform:"uppercase",letterSpacing:1,display:"block",marginBottom:2 }}>{nc.label}</span>
                            <span style={{ fontSize:13,color:sel?C.oscuro:C.gris,lineHeight:1.5 }}>{nivel}</span>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                  )}
                  <div style={{ marginTop:13,paddingTop:13,borderTop:`1px solid ${C.borde}` }}>
                    <label style={{ fontSize:11,color:C.gris,fontWeight:600,textTransform:"uppercase",letterSpacing:0.5,display:"block",marginBottom:3 }}>📎 Evidencia (opcional)</label>
                    <p style={{ fontSize:11,color:C.grisCl,margin:"0 0 5px 0",fontStyle:"italic" }}>{p.evidencia}</p>
                    <textarea value={evids[p.id]||""} onChange={e=>setEv(p.id,e.target.value)} placeholder="Describe brevemente la evidencia disponible…" rows={2}
                      style={{ width:"100%",padding:"8px 12px",background:C.fondo,border:`1px solid ${C.borde}`,borderRadius:7,color:C.oscuro,fontSize:13,outline:"none",resize:"vertical",fontFamily:"inherit",boxSizing:"border-box" }}/>
                  </div>
                </div>
              );
            })}
            <div style={{ background:`${dim.acento}08`,border:`1px solid ${dim.acento}22`,borderRadius:10,padding:16,marginBottom:24 }}>
              <p style={{ fontSize:11,color:dim.acento,fontWeight:700,letterSpacing:1,textTransform:"uppercase",margin:"0 0 6px 0" }}>📐 Indicador cuantitativo</p>
              <label style={{ fontSize:13,color:C.oscuro,display:"block",marginBottom:7 }}>{dim.indicadorObjetivo.label}</label>
              <input type="number" value={inds[dim.id]||""} onChange={e=>setInd(dim.id,e.target.value)} placeholder={dim.indicadorObjetivo.placeholder}
                style={{ padding:"10px 14px",width:180,background:C.blanco,border:`1px solid ${dim.acento}44`,borderRadius:8,color:C.oscuro,fontSize:14,outline:"none" }}/>
            </div>
            <div style={{ display:"flex",justifyContent:"space-between" }}>
              <button onClick={()=>navTo(pagina-1)} style={{ padding:"11px 22px",background:"transparent",border:`1px solid ${C.borde}`,borderRadius:8,color:C.gris,fontSize:13,cursor:"pointer" }}>← Anterior</button>
              <button onClick={()=>navTo(pagina===dims.length?7:pagina+1, true)} style={{ padding:"11px 26px",background:pagina===dims.length?`linear-gradient(135deg,${C.verde},#16A085)`:`linear-gradient(135deg,${C.verde},${C.azul})`,border:"none",borderRadius:8,color:"#fff",fontSize:13,fontWeight:700,cursor:"pointer" }}>
                {pagina===dims.length?"Ver Resultados y Guardar →":"Siguiente →"}
              </button>
            </div>
          </div>
        )}

        {/* RESULTADOS */}
        {(pagina===7||modo==="comparacion") && (
          <div style={{ maxWidth:840 }}>
            <div style={{ display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:24,flexWrap:"wrap",gap:10 }}>
              <div>
                <p style={{ fontSize:11,color:C.gris,textTransform:"uppercase",letterSpacing:1,margin:"0 0 4px 0" }}>Resultados</p>
                <h2 style={{ fontSize:22,fontWeight:800,color:C.oscuro,margin:0 }}>{modo==="comparacion"?"Comparación Entrada vs. Salida":"Resumen del Diagnóstico"}</h2>
              </div>
              <div style={{ display:"flex",gap:8,alignItems:"center" }}>
                {/* Aviso visual de estado de guardado */}
                {mantenimientoActivo && (
                  <div style={{display:"flex",alignItems:"center",gap:6,padding:"6px 12px",background:"#FFF3DC",border:"1px solid #E8A020",borderRadius:8,fontSize:11.5,color:"#8A6414",fontWeight:600,maxWidth:220}}>
                    🔧 Sistema en mantenimiento. No se puede guardar por ahora.
                  </div>
                )}
                {diagActual?._borrador
                  ? <div style={{display:"flex",alignItems:"center",gap:6,padding:"6px 12px",background:"#FFF8EC",border:"1px solid #E8A020",borderRadius:8,fontSize:12,color:"#A07820",fontWeight:600}}>
                      📝 Borrador guardado automáticamente
                    </div>
                  : diagActual?.fechaGuardado
                    ? <div style={{display:"flex",alignItems:"center",gap:6,padding:"6px 12px",background:"#EAF7F2",border:"1px solid #3BAD8A",borderRadius:8,fontSize:12,color:"#16A085",fontWeight:600}}>
                        ✓ Guardado
                      </div>
                    : null
                }
                <button onClick={()=>setShowModal(true)} disabled={mantenimientoActivo} title={mantenimientoActivo?"Deshabilitado durante el mantenimiento del sistema":""}
                  style={{ padding:"10px 20px",background:mantenimientoActivo?"#C8CDD4":`linear-gradient(135deg,${C.verde},#16A085)`,border:"none",borderRadius:8,color:"#fff",fontSize:13,fontWeight:800,cursor:mantenimientoActivo?"not-allowed":"pointer",boxShadow:mantenimientoActivo?"none":`0 2px 8px ${C.verde}44`,opacity:mantenimientoActivo?0.75:1 }}>
                  💾 Guardar diagnóstico
                </button>
                <button onClick={()=>setShowFicha(true)} style={{ padding:"10px 18px",background:`linear-gradient(135deg,${C.headerBg},${C.azul})`,border:"none",borderRadius:8,color:"#fff",fontSize:13,fontWeight:700,cursor:"pointer" }}>📄 Ver ficha PDF</button>
                <button onClick={async()=>{
                  try {
                    const esFinal = modo==="salida";
                    const datosActuales = esFinal ? datosS : datosE;
                    const indsActuales = esFinal ? indS : indE;
                    const html = buildFichaIndividualHTML(dims, infoGeneral, datosActuales, indsActuales, programa, esFinal);
                    await descargarFichaPDF(html, { tipo: esFinal?"final":"inicial", empresa: infoGeneral?.empresa||"Sin_nombre", programaId: programa?.id, programaNombre: programa?.nombre, diagId: diagActual?.id });
                  } catch(err) { alert("Error al generar el PDF: " + err.message); }
                }} style={{ padding:"10px 18px",background:`${C.verde}12`,border:`1px solid ${C.verde}44`,borderRadius:8,color:C.verde,fontSize:13,fontWeight:700,cursor:"pointer" }}>⬇ Descargar Ficha</button>
              </div>
            </div>
            {pgE===null&&pgS!==null&&(
              <div style={{ display:"grid",gridTemplateColumns:"1fr",gap:12,marginBottom:22,maxWidth:260 }}>
                <div style={{ background:C.blanco,border:`1px solid ${C.verde}33`,borderRadius:12,padding:"16px",textAlign:"center" }}>
                  <div style={{ fontSize:10,color:C.gris,letterSpacing:1,textTransform:"uppercase",marginBottom:5 }}>Puntaje Final</div>
                  <div style={{ fontSize:32,fontWeight:800,color:C.verde }}>{pgS.toFixed(2)}</div>
                  <div style={{ fontSize:11,color:getNivel(pgS).color,fontWeight:600 }}>{getNivel(pgS).label}</div>
                </div>
              </div>
            )}
            {pgE!==null&&pgS!==null&&(
              <div style={{ display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:12,marginBottom:22 }}>
                {[{l:"Puntaje Base",v:pgE,c:C.azul},{l:"Puntaje Final",v:pgS,c:C.verde},{l:"Brecha Alcanzada",v:calcBrecha(pgE,pgS),c:"#9B59B6",pct:true}].map(s=>(
                  <div key={s.l} style={{ background:C.blanco,border:`1px solid ${s.c}33`,borderRadius:12,padding:"16px",textAlign:"center" }}>
                    <div style={{ fontSize:10,color:C.gris,letterSpacing:1,textTransform:"uppercase",marginBottom:5 }}>{s.l}</div>
                    <div style={{ fontSize:32,fontWeight:800,color:s.c }}>{s.v!==null?(s.pct?`${s.v.toFixed(0)}%`:s.v.toFixed(2)):"—"}</div>
                    {!s.pct&&s.v!==null&&<div style={{ fontSize:11,color:getNivel(s.v).color,fontWeight:600 }}>{getNivel(s.v).label}</div>}
                  </div>
                ))}
              </div>
            )}
            <div style={{ background:C.blanco,border:`1px solid ${C.borde}`,borderRadius:12,overflow:"hidden",marginBottom:22 }}>
              <div style={{ display:"grid",gridTemplateColumns:pgE&&pgS?"2fr 1fr 1fr 1fr":"2fr 1fr 1fr",padding:"10px 18px",borderBottom:`1px solid ${C.borde}`,fontSize:10,letterSpacing:1,color:C.gris,textTransform:"uppercase",background:C.fondo }}>
                <span>Dimensión</span><span style={{textAlign:"center"}}>{(!pgE&&pgS)?"Final":"Base"}</span>
                {pgE&&pgS&&<span style={{textAlign:"center"}}>Final</span>}
                <span style={{textAlign:"center"}}>{pgE&&pgS?"% Brecha":"Nivel"}</span>
              </div>
              {dims.map((d,i)=>{
                const pe=pdim(d,datosE); const ps=pdim(d,datosS);
                const brecha=pe!==null&&ps!==null?calcBrecha(pe,ps):null;
                const nE=pe!==null?getNivel(pe):null; const nS=ps!==null?getNivel(ps):null;
                const soloS=!pgE&&!!pgS; const bV=soloS?ps:pe; const bN=soloS?nS:nE;
                return (
                  <div key={d.id} style={{ display:"grid",gridTemplateColumns:pgE&&pgS?"2fr 1fr 1fr 1fr":"2fr 1fr 1fr",padding:"12px 18px",borderBottom:i<dims.length-1?`1px solid ${C.borde}`:"none",alignItems:"center" }}>
                    <div style={{ display:"flex",alignItems:"center",gap:8 }}><span style={{ fontSize:13,color:C.oscuro }}>{d.nombre}</span></div>
                    <div style={{ textAlign:"center" }}>{bN?<span style={{ fontSize:14,fontWeight:700,color:bN.color,background:`${bN.color}15`,padding:"3px 10px",borderRadius:6 }}>{bV.toFixed(1)}</span>:<span style={{color:C.grisCl}}>—</span>}</div>
                    {pgE&&pgS&&<div style={{ textAlign:"center" }}>{nS?<span style={{ fontSize:14,fontWeight:700,color:nS.color,background:`${nS.color}15`,padding:"3px 10px",borderRadius:6 }}>{ps.toFixed(1)}</span>:<span style={{color:C.grisCl}}>—</span>}</div>}
                    <div style={{ textAlign:"center" }}>
                      {pgE&&pgS?(brecha!==null?(<div><div style={{ fontSize:13,fontWeight:700,color:brecha>=50?C.verde:brecha>=25?"#D4AC0D":"#E74C3C" }}>{brecha.toFixed(0)}%</div><div style={{ height:4,background:C.fondo,borderRadius:2,marginTop:3,overflow:"hidden" }}><div style={{ width:`${brecha}%`,height:"100%",background:brecha>=50?C.verde:brecha>=25?"#D4AC0D":"#E74C3C" }}/></div></div>):<span style={{color:C.grisCl}}>—</span>)
                      :(bN?<span style={{ fontSize:11,color:bN.color,fontWeight:600 }}>{bN.label}</span>:<span style={{color:C.grisCl}}>—</span>)}
                    </div>
                  </div>
                );
              })}
            </div>
            <div style={{ background:C.blanco,border:`1px solid ${C.borde}`,borderRadius:12,overflow:"hidden" }}>
              <div style={{ padding:"9px 18px",borderBottom:`1px solid ${C.borde}`,fontSize:10,letterSpacing:1,color:C.gris,textTransform:"uppercase",background:C.fondo }}>Escala de Interpretación</div>
              {[{r:"1.0–1.9",n:"Crítico",c:"#E74C3C",d:"Sin prácticas mínimas. Brechas importantes."},{r:"2.0–2.9",n:"Inicial",c:"#E67E22",d:"Prácticas informales. Requiere fortalecimiento urgente."},{r:"3.0–3.9",n:"En Desarrollo",c:"#D4AC0D",d:"Capacidades básicas con oportunidades de mejora."},{r:"4.0–4.4",n:"Consolidado",c:C.verde,d:"Gestión adecuada. Optimización puntual."},{r:"4.5–5.0",n:"Avanzado",c:C.azul,d:"Alto desarrollo. Puede ser referente."}].map((row,i)=>(
                <div key={i} style={{ display:"grid",gridTemplateColumns:"90px 120px 1fr",padding:"10px 18px",borderBottom:i<4?`1px solid ${C.borde}`:"none",alignItems:"center",gap:12 }}>
                  <span style={{ fontSize:12,fontFamily:"monospace",color:row.c }}>{row.r}</span>
                  <span style={{ fontSize:11,fontWeight:700,color:row.c,background:`${row.c}15`,padding:"3px 8px",borderRadius:5,textAlign:"center" }}>{row.n}</span>
                  <span style={{ fontSize:12,color:C.gris }}>{row.d}</span>
                </div>
              ))}
            </div>

            {/* ── OBSERVACIONES PARA FICHA DEL MENTOR ── */}
            <div style={{ marginTop:20, background:C.blanco, border:`1px solid ${C.borde}`, borderRadius:12, overflow:"hidden" }}>
              <div style={{ padding:"12px 18px", borderBottom:`1px solid ${C.borde}`, background:C.fondo, display:"flex", alignItems:"center", justifyContent:"space-between" }}>
                <div>
                  <div style={{ fontSize:10, letterSpacing:1, color:C.gris, textTransform:"uppercase", marginBottom:2 }}>Observaciones del Consultor</div>
                  <div style={{ fontSize:13, fontWeight:700, color:C.oscuro }}>Nota sobre la empresa para el mentor</div>
                  <div style={{ fontSize:11, color:C.gris, marginTop:3, maxWidth:420 }}>Ideal para anotar: qué espera el emprendedor de la mentoría, su disposición real, y si quien participa tiene poder de decisión en la empresa.</div>
                </div>
                <label style={{ display:"flex", alignItems:"center", gap:8, cursor:"pointer", userSelect:"none" }}>
                  <div style={{ position:"relative", width:40, height:22, flexShrink:0 }} onClick={()=>setInfoGeneral(p=>({...p, obsEnMentor:!p.obsEnMentor}))}>
                    <div style={{ position:"absolute", inset:0, borderRadius:11, background:infoGeneral.obsEnMentor?C.verde:C.borde, transition:"background 0.2s" }}/>
                    <div style={{ position:"absolute", top:3, left:infoGeneral.obsEnMentor?20:3, width:16, height:16, borderRadius:"50%", background:"#fff", transition:"left 0.2s", boxShadow:"0 1px 3px rgba(0,0,0,0.2)" }}/>
                  </div>
                  <span style={{ fontSize:12, fontWeight:600, color:infoGeneral.obsEnMentor?C.verde:C.gris }}>
                    {infoGeneral.obsEnMentor ? "✓ Incluir en ficha del mentor" : "No incluir en ficha del mentor"}
                  </span>
                </label>
              </div>
              <div style={{ padding:"16px 18px" }}>
                <textarea
                  value={infoGeneral.notaMentor||""}
                  onChange={e=>setInfoGeneral(p=>({...p, notaMentor:e.target.value}))}
                  placeholder="Ej: El emprendedor espera principalmente ayuda para ordenar sus finanzas. Buena disposición, aunque asiste por exigencia de la empresa mandante más que por decisión propia. Quien participa (el dueño) SÍ tiene poder de decisión total. Priorizar trabajo en gestión de personas..."
                  rows={4}
                  style={{ width:"100%", padding:"10px 14px", background:C.fondo, border:`1.5px solid ${infoGeneral.obsEnMentor?C.verde:C.borde}`, borderRadius:8, color:C.oscuro, fontSize:13, outline:"none", resize:"vertical", fontFamily:"inherit", boxSizing:"border-box", lineHeight:1.6, transition:"border-color 0.2s" }}
                />
                {infoGeneral.obsEnMentor && (
                  <div style={{ display:"flex", alignItems:"center", gap:6, marginTop:8, fontSize:11, color:C.verde }}>
                    ✓ Esta nota aparecerá en la sección "Nota para el mentor" de la ficha
                  </div>
                )}
                {!infoGeneral.obsEnMentor && infoGeneral.notaMentor && (
                  <div style={{ display:"flex", alignItems:"center", gap:6, marginTop:8, fontSize:11, color:C.gris }}>
                    La nota está escrita pero no se incluirá en la ficha del mentor hasta que actives la opción
                  </div>
                )}
              </div>
            </div>

          </div>
        )}
      </div>

      {/* Botones header diagnóstico */}
      <div style={{ position:"absolute",top:12,right:20,display:"flex",gap:8,zIndex:50 }}>
        <button onClick={()=>{ if(pagina>0){ navTo(pagina-1); } else { onVolver(); } }} style={{ padding:"7px 13px",borderRadius:6,border:`1px solid ${C.borde}`,background:C.blanco,color:C.gris,cursor:"pointer",fontSize:12,fontWeight:600,boxShadow:"0 1px 4px rgba(0,0,0,0.08)" }}>← Volver</button>
        <button onClick={()=>setShowPw(true)} style={{ padding:"7px 13px",borderRadius:6,border:`1px solid ${C.borde}`,background:C.blanco,color:C.gris,cursor:"pointer",fontSize:12,fontWeight:600,boxShadow:"0 1px 4px rgba(0,0,0,0.08)" }}>✏️ Editar</button>
      </div>
    </div>
  );
}


/* ── Botón de sincronización manual ── */
function SyncButton({ proyectos }) {
  const [estado, setEstado] = useState("idle"); // idle | syncing | ok | error

  const sincronizar = async () => {
    setEstado("syncing");
    try {
      await sbSet("proyectos-v1", proyectos);
      setEstado("ok");
      setTimeout(() => setEstado("idle"), 3000);
    } catch(e) {
      setEstado("error");
      setTimeout(() => setEstado("idle"), 3000);
    }
  };

  const labels = {
    idle: "☁ Sincronizar",
    syncing: "⏳ Sincronizando...",
    ok: "✓ Sincronizado",
    error: "✕ Error",
  };
  const colors = {
    idle: "rgba(255,255,255,0.15)",
    syncing: "#E8A020",
    ok: C.verde,
    error: "#E74C3C",
  };

  return (
    <button onClick={sincronizar} disabled={estado==="syncing"} style={{
      padding:"6px 14px", borderRadius:6, border:"none",
      background: colors[estado], color:"#fff",
      fontSize:12, fontWeight:600, cursor: estado==="syncing"?"not-allowed":"pointer",
      transition:"all 0.3s"
    }}>
      {labels[estado]}
    </button>
  );
}

/* ═══════════════════════════════════════════
   ROOT
═══════════════════════════════════════════ */

/* ═══════════════════════════════════════════
   RED DE SEGURIDAD — si una pantalla falla, muestra el error en vez de quedar en blanco
═══════════════════════════════════════════ */
class ErrorBoundary extends Component {
  constructor(props) { super(props); this.state = { error: null }; }
  static getDerivedStateFromError(error) { return { error }; }
  componentDidCatch(error, info) { console.error("Error en pantalla:", error, info); }
  render() {
    if (!this.state.error) return this.props.children;
    return (
      <div style={{ flex:1, display:"flex", alignItems:"center", justifyContent:"center", padding:40 }}>
        <div style={{ maxWidth:520, background:"#FFF8F8", border:"2px solid #E74C3C", borderRadius:14, padding:"28px 32px" }}>
          <div style={{ fontSize:32, marginBottom:8 }}>⚠️</div>
          <div style={{ fontSize:16, fontWeight:800, color:"#C0392B", marginBottom:8 }}>Esta pantalla tuvo un problema</div>
          <p style={{ fontSize:13, color:"#555", margin:"0 0 12px 0" }}>Tu información guardada está a salvo. Puedes volver e intentar de nuevo; si se repite, envía este mensaje a quien administra la plataforma:</p>
          <pre style={{ fontSize:11, background:"#fff", border:"1px solid #F0C8C8", borderRadius:8, padding:10, whiteSpace:"pre-wrap", wordBreak:"break-word", color:"#7A2A2A", margin:"0 0 16px 0" }}>{String(this.state.error?.message||this.state.error)}</pre>
          <button onClick={()=>{ this.setState({ error:null }); this.props.onVolver?.(); }} style={{ padding:"10px 22px", background:"#E74C3C", border:"none", borderRadius:8, color:"#fff", fontWeight:700, cursor:"pointer" }}>← Volver</button>
        </div>
      </div>
    );
  }
}

export default function App() {
  const [logueado, setLogueado] = useState(false);
  const [proyectos, setProyectos] = useState([]);
  const [cargando, setCargando] = useState(true);
  const [proyectoActivo, setProyectoActivo] = useState(null);
  const [diagActivo, setDiagActivo] = useState(null); // {diag, esNuevo}
  const [avisoPlanilla, setAvisoPlanilla] = useState(null);
  const [dims, setDims] = useState(DIMS_BASE); // arranca con el respaldo hardcodeado; se reemplaza abajo si Supabase responde bien
  const [showBackup, setShowBackup] = useState(false);
  const [importError, setImportError] = useState("");
  const [syncStatus, setSyncStatus] = useState("ok"); // "ok" | "saving" | "error"
  const [syncError, setSyncError] = useState("");
  const [showPapelera, setShowPapelera] = useState(false);
  const [showBaseEmpresas, setShowBaseEmpresas] = useState(false);
  const [showCentroDescargas, setShowCentroDescargas] = useState(false);
  const [historialDescargas, setHistorialDescargas] = useState(() => leerHistorialDescargas());
  const [redescargando, setRedescargando] = useState(null); // id de la entrada en proceso
  const [papelera, setPapelera] = useState(() => {
    try { return JSON.parse(localStorage.getItem("papelera-v1") || "[]"); } catch(e) { return []; }
  });

  // ── Presencia: quién más está activo en la plataforma ahora mismo ──────────
  const [miNombre, setMiNombre] = useState(() => {
    try { return localStorage.getItem("cidere_user_name") || ""; } catch(e) { return ""; }
  });
  const [showNombrePrompt, setShowNombrePrompt] = useState(false);
  const [presentes, setPresentes] = useState([]);
  const [showPresenciaPanel, setShowPresenciaPanel] = useState(false);
  const sessionIdRef = useRef(null);
  const actividadRef = useRef(""); // texto de "qué estoy haciendo ahora", leído por el heartbeat sin causar re-render
  const setMiActividad = (txt) => { actividadRef.current = txt || ""; };
  if (!sessionIdRef.current) {
    try {
      let sid = localStorage.getItem("cidere_session_id");
      if (!sid) { sid = (crypto?.randomUUID?.() || ("s_"+Date.now()+"_"+Math.random().toString(36).slice(2))); localStorage.setItem("cidere_session_id", sid); }
      sessionIdRef.current = sid;
    } catch(e) { sessionIdRef.current = "s_"+Date.now(); }
  }

  // ── Modo mantenimiento (solo administrador puede activarlo) ────────────────
  const [esAdmin, setEsAdmin] = useState(() => {
    try { return localStorage.getItem("cidere_is_admin") === "1"; } catch(e) { return false; }
  });
  const [esExterno, setEsExterno] = useState(() => {
    try { return localStorage.getItem("cidere_externo_programa_id") || null; } catch(e) { return null; }
  });
  const [mantenimiento, setMantenimiento] = useState(null); // {activo, activadoPor, activadoEn, expiraEn}
  const MANTENIMIENTO_DURACION_MIN = 30;
  const mantenimientoActivo = !!(mantenimiento?.activo && new Date(mantenimiento.expiraEn) > new Date());

  const desbloquearAdmin = () => {
    const pw = window.prompt("Contraseña de administrador:");
    if (pw === "Cidere123") {
      setEsAdmin(true);
      try { localStorage.setItem("cidere_is_admin", "1"); } catch(e) {}
    } else if (pw !== null) {
      window.alert("Contraseña incorrecta.");
    }
  };

  const salirAdmin = () => {
    setEsAdmin(false);
    try { localStorage.removeItem("cidere_is_admin"); } catch(e) {}
  };

  const desbloquearExterno = () => {
    const pw = window.prompt("Contraseña de acceso externo:");
    if (pw === null) return;
    const prog = proyectos.find(p => p.passwordExterna && p.passwordExterna === pw);
    if (prog) {
      setEsExterno(prog.id);
      setProyectoActivo(prog);
      try { localStorage.setItem("cidere_externo_programa_id", prog.id); } catch(e) {}
    } else {
      window.alert("Contraseña incorrecta.");
    }
  };

  const salirExterno = () => {
    setEsExterno(null);
    setProyectoActivo(null);
    setDiagActivo(null);
    setLogueado(false);
    try { localStorage.removeItem("cidere_externo_programa_id"); } catch(e) {}
  };

  // Si hay una sesión de acceso externo guardada (recarga de página), reengancha proyectoActivo
  // apenas los proyectos terminen de cargar. Si el programa ya no existe o no tiene esa contraseña
  // activa, cierra la sesión externa por seguridad.
  useEffect(() => {
    if (!esExterno || proyectos.length === 0 || proyectoActivo) return;
    const prog = proyectos.find(p => p.id === esExterno && p.passwordExterna);
    if (prog) setProyectoActivo(prog);
    else salirExterno();
  }, [esExterno, proyectos, proyectoActivo]);

  const toggleMantenimiento = async () => {
    if (mantenimientoActivo) {
      const nuevo = { activo:false, activadoPor:miNombre, activadoEn:new Date().toISOString(), expiraEn:new Date().toISOString() };
      setMantenimiento(nuevo);
      await setMantenimientoRemoto(nuevo);
    } else {
      const ahora = new Date();
      const expira = new Date(ahora.getTime() + MANTENIMIENTO_DURACION_MIN*60000);
      const nuevo = { activo:true, activadoPor:miNombre||"Administrador", activadoEn:ahora.toISOString(), expiraEn:expira.toISOString() };
      setMantenimiento(nuevo);
      await setMantenimientoRemoto(nuevo);
    }
  };

  useEffect(()=>{
    (async()=>{
      try {
        // Cargar desde Supabase Y localStorage, luego hacer merge
        const [data, local, papeleraRemota] = await Promise.all([
          sbGet("proyectos-v1").catch(() => null),
          Promise.resolve(localStorage.getItem("proyectos-v1")),
          sbGet("papelera-v1").catch(() => null)
        ]);
        const sbData  = data && Array.isArray(data) ? data : null;
        const lcData  = local ? JSON.parse(local) : null;

        // IDs de diagnósticos eliminados a propósito — no deben "resucitar" aunque aparezcan en un localStorage viejo
        const papeleraLocal = (() => { try { return JSON.parse(localStorage.getItem("papelera-v1")||"[]"); } catch(e){ return []; } })();
        const papeleraCombinada = [...(Array.isArray(papeleraRemota)?papeleraRemota:[]), ...papeleraLocal];
        const idsEliminados = new Set(
          papeleraCombinada.filter(it=>it.tipo==="diagnostico").map(it=>it.diagnostico?.id).filter(Boolean)
        );

        if (sbData && lcData) {
          // MERGE: no perder diagnósticos que están solo en localStorage — pero respetando eliminaciones ya hechas
          const sbDiagIds = new Set();
          sbData.forEach(p => (p.diagnosticos||[]).forEach(d => sbDiagIds.add(p.id+"::"+d.id)));
          let huboCambios = false;
          const merged = sbData.map(prog => {
            const lcProg = lcData.find(lp => lp.id === prog.id);
            if (!lcProg) return prog;
            const soloLocales = (lcProg.diagnosticos||[]).filter(d => !sbDiagIds.has(prog.id+"::"+d.id) && !idsEliminados.has(d.id));
            if (soloLocales.length > 0) {
              huboCambios = true;
              return {...prog, diagnosticos:[...(prog.diagnosticos||[]), ...soloLocales]};
            }
            return prog;
          });
          setProyectos(merged);
          localStorage.setItem("proyectos-v1", JSON.stringify(merged));
          if (huboCambios) {
            // Subir a Supabase los datos locales recuperados
            sbSet("proyectos-v1", merged).catch(console.error);
          }
        } else if (sbData) {
          setProyectos(sbData);
          localStorage.setItem("proyectos-v1", JSON.stringify(sbData));
        } else if (lcData) {
          setProyectos(lcData);
          sbSet("proyectos-v1", lcData).catch(console.error);
        }

        // Sincronizar papelera local con la remota (unión, sin duplicar por id de diagnóstico)
        if (papeleraCombinada.length > 0) {
          const vistos = new Set();
          const papeleraUnificada = papeleraCombinada.filter(it=>{
            const key = it.tipo==="diagnostico" ? "d:"+it.diagnostico?.id : "p:"+it.programa?.id;
            if (vistos.has(key)) return false;
            vistos.add(key);
            return true;
          }).slice(0,100);
          setPapelera(papeleraUnificada);
          try { localStorage.setItem("papelera-v1", JSON.stringify(papeleraUnificada)); } catch(e){}
          sbSet("papelera-v1", papeleraUnificada).catch(()=>{});
        }
      } catch(_) {
        try {
          const local = localStorage.getItem("proyectos-v1");
          if (local) setProyectos(JSON.parse(local));
        } catch(__) {}
      }
      setCargando(false);
    })();
  },[]);

  // ── Cargar dimensiones/preguntas configurables desde Supabase, según el programa ABIERTO ──
  // Cada programa usa su propio "programa_id" en las tablas: si el programa tiene un "configId"
  // asignado (caso de CMPC, vinculado manualmente) se usa ese; si no, se usa su propio id real
  // (caso de cualquier programa nuevo creado de aquí en adelante — no hay que inventar nombres).
  // Un programa nuevo sin ninguna dimensión configurada arranca con dims=[] (vacío), NO con el
  // respaldo de CMPC — así el usuario ve claramente que debe configurarlo desde el Editor de
  // Contenido, en vez de ver por error las dimensiones de otro programa.
  // Solo ante un error real de red/servidor (no ante "simplemente no configurado todavía") se
  // usa DIMS_BASE como último respaldo, y solo para el programa CMPC.
  const recargarDims = async () => {
    if (!proyectoActivo) return;
    const programaConfigId = proyectoActivo.configId || proyectoActivo.id;
    const dimsRemotas = await sbGetDimsPrograma(programaConfigId);
    if (dimsRemotas !== null) {
      setDims(dimsRemotas);
    } else {
      console.warn("Error de red/servidor cargando dimensiones para el programa", programaConfigId, "— usando respaldo si corresponde.");
      setDims(programaConfigId === "cmpc" ? DIMS_BASE : []);
    }
  };
  useEffect(() => { recargarDims(); }, [proyectoActivo?.id]);

  // Migración: limpiar _borrador:true de diagnósticos que sí tienen fechaGuardado
  useEffect(() => {
    if (proyectos.length === 0) return;
    let huboFix = false;
    const fixed = proyectos.map(p => ({
      ...p,
      diagnosticos: (p.diagnosticos||[]).map(d => {
        // Si tiene _borrador:true pero ya tiene fechaGuardado o fechaInicial → ya fue guardado
        if (d._borrador && (d.fechaGuardado || d.fechaInicial)) {
          huboFix = true;
          return { ...d, _borrador: false };
        }
        return d;
      })
    }));
    if (huboFix) {
      setProyectos(fixed);
      try { localStorage.setItem("proyectos-v1", JSON.stringify(fixed)); } catch(_){}
      sbSet("proyectos-v1", fixed).catch(console.error);
    }
  }, [proyectos.length]);

  // Pedir nombre/iniciales la primera vez que alguien entra, para identificarlo en "presencia"
  useEffect(() => {
    if (logueado && !miNombre) setShowNombrePrompt(true);
  }, [logueado, miNombre]);

  // Presencia: heartbeat + polling reutilizando la misma tabla "proyectos" ya existente
  useEffect(() => {
    if (!logueado || !miNombre) return;
    const sid = sessionIdRef.current;
    let activo = true;

    const latir = async () => {
      const lista = await actualizarPresencia(sid, miNombre, actividadRef.current);
      if (activo && lista) setPresentes(lista);
    };
    const consultar = async () => {
      const lista = await leerPresencia();
      if (activo) setPresentes(lista);
    };
    const consultarMantenimiento = async () => {
      const m = await leerMantenimiento();
      if (activo) setMantenimiento(m);
    };

    latir(); consultarMantenimiento();
    const hbInterval = setInterval(latir, 15000);
    const pollInterval = setInterval(consultar, 10000);
    const mantInterval = setInterval(consultarMantenimiento, 10000);
    const salir = () => { salirPresencia(sid); };
    window.addEventListener("beforeunload", salir);

    return () => {
      activo = false;
      clearInterval(hbInterval); clearInterval(pollInterval); clearInterval(mantInterval);
      window.removeEventListener("beforeunload", salir);
      salir();
    };
  }, [logueado, miNombre]);


  const saveProyectos = async (lista) => {
    setProyectos(lista);
    // Guardar localmente primero — instantáneo
    try { localStorage.setItem("proyectos-v1", JSON.stringify(lista)); } catch(_){}
    // Sincronizar con Supabase con indicador y reintento
    setSyncStatus("saving");
    const intentarSync = async (intentos=0) => {
      try {
        await sbSet("proyectos-v1", lista);
        setSyncStatus("ok");
        setSyncError("");
      } catch(e) {
        if (intentos < 2) {
          // Reintentar hasta 2 veces con delay
          setTimeout(() => intentarSync(intentos+1), 2000);
        } else {
          setSyncStatus("error");
          setSyncError("No se pudo sincronizar con el servidor. Los datos están guardados localmente, pero no estarán disponibles desde otros dispositivos hasta que se restaure la conexión.");
          console.error("sbSet falló tras 3 intentos:", e);
        }
      }
    };
    intentarSync();
  };

  const guardarEnPapelera = (item) => {
    const entrada = { ...item, _eliminadoEn: new Date().toISOString() };
    const nueva = [entrada, ...papelera].slice(0, 100); // máximo 100 ítems
    setPapelera(nueva);
    try { localStorage.setItem("papelera-v1", JSON.stringify(nueva)); } catch(e) {}
    sbSet("papelera-v1", nueva).catch(()=>{}); // sincronizar para que la eliminación "pegue" en todos los dispositivos
  };

  const crearPrograma = (p) => saveProyectos([...proyectos,{...p,diagnosticos:[]}]);
  const editarPrograma = (p) => saveProyectos(proyectos.map(x=>x.id===p.id?{...x,...p,diagnosticos:x.diagnosticos}:x));
  const eliminarPrograma = (id) => {
    const prog = proyectos.find(p=>p.id===id);
    if (prog) guardarEnPapelera({ tipo:"programa", programa: prog });
    saveProyectos(proyectos.filter(p=>p.id!==id));
  };
  const eliminarDiag = (diagId) => {
    const diag = (proyectoActivo?.diagnosticos||[]).find(d=>d.id===diagId);
    if (diag) guardarEnPapelera({ tipo:"diagnostico", diagnostico: diag, programaId: proyectoActivo.id, programaNombre: proyectoActivo.nombre });
    const updated = proyectos.map(p=>p.id===proyectoActivo.id?{...p,diagnosticos:(p.diagnosticos||[]).filter(d=>d.id!==diagId)}:p);
    saveProyectos(updated);
    setProyectoActivo(updated.find(p=>p.id===proyectoActivo.id));
    // Planilla de indicadores: al eliminar un diagnóstico publicado, se limpian de la planilla los puntajes
    // (e indicadores) de ese bloque. La fila de la empresa y sus otras columnas (talleres, tests…) no se borran.
    const urlPl = proyectoActivo?.webhookIndicadores;
    if (diag && urlPl && !diag._borrador && (diag.tipo==="entrada" || diag.tipo==="salida")) {
      const pubQuedan = (updated.find(p=>p.id===proyectoActivo.id)?.diagnosticos||[]).filter(d=>!d._borrador);
      const emp = (diag.infoGeneral?.empresa||"").trim();
      const bloque = diag.tipo==="salida" ? "final" : "inicial";
      const quedaOtro = pubQuedan.some(d=>d.tipo===diag.tipo && _mismaEmpresa(d.infoGeneral?.empresa, emp));
      if (emp && !quedaOtro) {
        const msg = (ok, t) => { setAvisoPlanilla({ c: ok?"#3BAD8A":"#E74C3C", msg:t }); setTimeout(()=>setAvisoPlanilla(null), 6000); };
        enviarAccionAPlanilla(urlPl, { accion:"borrar", programa:proyectoActivo.nombre, empresa:emp, bloque, dimensiones:(dims||[]).map(d=>d.nombre) })
          .then(r => r.ok ? msg(true, "✓ Se limpiaron de la planilla los puntajes " + bloque + "es de " + emp)
                          : msg(false, "No se pudo limpiar la planilla: " + (r.detalle||"error") + ". Bórralo a mano en la hoja Datos."));
      }
    }
  };
  const guardarDiag = (rec) => {
    // Si el id termina en _final_new, es un diagnóstico final nuevo — quitar el sufijo
    const recFinal = rec.id.endsWith("_final_new")
      ? {...rec, id: rec.id.replace("_final_new","")+"_final"}
      : rec;
    const updated = proyectos.map(p=>{
      if(p.id!==proyectoActivo.id) return p;
      const existe = (p.diagnosticos||[]).some(d=>d.id===recFinal.id);
      const diags = existe
        ? (p.diagnosticos||[]).map(d=>d.id===recFinal.id?recFinal:d)
        : [...(p.diagnosticos||[]),recFinal];
      return {...p,diagnosticos:diags};
    });
    saveProyectos(updated);
    const progAct = updated.find(p=>p.id===proyectoActivo.id);
    setProyectoActivo(progAct);
    // Conserva la clave del formulario abierto: el autoguardado cambia el id del diagnóstico y, sin esto,
    // el formulario se reiniciaba (volvía a "preguntas base") tras responder la primera pregunta.
    setDiagActivo(prev => ({ diag:recFinal, esNuevo:false, k: prev?.k || prev?.diag?.id || "nuevo" }));

    // Planilla de indicadores: al publicar (no borrador) un diagnóstico inicial o final, o al editarlo,
    // se completa/actualiza la fila de esa empresa con todo lo que ya se sabe de ella.
    if (!recFinal._borrador && (recFinal.tipo==="salida" || recFinal.tipo==="entrada") && progAct?.webhookIndicadores) {
      const pub = (progAct.diagnosticos||[]).filter(d=>!d._borrador);
      const ini = recFinal.tipo==="salida" ? diagInicialDeCierre(pub, recFinal) : recFinal;
      const fin = recFinal.tipo==="salida" ? recFinal : diagFinalDeInicial(pub, recFinal);
      const fila = filaIndicadoresCierre(dims, ini, fin);
      if (fila.empresa) {
        enviarFilaAPlanilla(progAct.webhookIndicadores, progAct.nombre, fila).then(r=>{
          setAvisoPlanilla(r.ok ? (r.confirmado===false ? { c:"#E8A020", msg:"Enviado, pero Google no confirmó la recepción. Revisa la planilla; si no aparece, revisa el acceso del script." } : { c:"#3BAD8A", msg:"✓ Empresa actualizada en la planilla de indicadores" })
                                : { c:"#E74C3C", msg:"No se pudo enviar a la planilla: " + (r.detalle||"error") + ". Puedes reenviar desde 📊 Indicadores de cierre." });
          setTimeout(()=>setAvisoPlanilla(null), 6000);
        });
      }
    }
  };

  const guardarWebhookIndicadores = (url) => {
    const updated = proyectos.map(p=>p.id===proyectoActivo.id?{...p,webhookIndicadores:url||undefined}:p);
    saveProyectos(updated);
    setProyectoActivo(updated.find(p=>p.id===proyectoActivo.id));
  };

  // Aplica actualizaciones a varios diagnósticos de una sola vez (usado por la actualización masiva
  // desde la Base de Empresas). actualizaciones: [{ diagId, infoGeneral, indicadoresEntrada, indicadoresSalida }]
  const actualizarDiagnosticosMasivo = (actualizaciones) => {
    const updated = proyectos.map(p=>{
      if(p.id!==proyectoActivo.id) return p;
      const diags = (p.diagnosticos||[]).map(d=>{
        const act = actualizaciones.find(a=>a.diagId===d.id);
        if (!act) return d;
        return {
          ...d,
          infoGeneral: act.infoGeneral ? {...d.infoGeneral, ...act.infoGeneral} : d.infoGeneral,
          indicadoresEntrada: act.indicadoresEntrada ? {...(d.indicadoresEntrada||{}), ...act.indicadoresEntrada} : d.indicadoresEntrada,
          indicadoresSalida: act.indicadoresSalida ? {...(d.indicadoresSalida||{}), ...act.indicadoresSalida} : d.indicadoresSalida,
        };
      });
      return {...p, diagnosticos:diags};
    });
    saveProyectos(updated);
    setProyectoActivo(updated.find(p=>p.id===proyectoActivo.id));
  };

  const exportarBackup = () => {
    try {
      const backup = { version:"1.0", fecha:new Date().toISOString(), proyectos };
      const json = JSON.stringify(backup, null, 2);
      const dataUri = "data:application/json;charset=utf-8," + encodeURIComponent(json);
      const a = document.createElement("a");
      a.href = dataUri;
      a.download = "backup-cidere-" + new Date().toLocaleDateString("es-CL").replace(/\//g,"-") + ".json";
      a.click();
    } catch(err) {
      alert("Error al exportar: " + err.message);
    }
  };

  const importarBackup = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const data = JSON.parse(ev.target.result);
        if (!data.proyectos || !Array.isArray(data.proyectos)) throw new Error("Formato inválido");
        // Guardar localmente primero — nunca bloquea
        const lista = data.proyectos;
        setProyectos(lista);
        try { localStorage.setItem("proyectos-v1", JSON.stringify(lista)); } catch(_){}
        // Sincronizar Supabase en background sin bloquear
        sbSet("proyectos-v1", lista).catch(()=>{});
        setShowBackup(false);
        setImportError("");
        alert("✓ Backup restaurado. " + lista.length + " programa(s) importado(s).");
      } catch(err) {
        setImportError("Archivo inválido. Asegúrate de importar un backup exportado desde esta aplicación.");
      }
    };
    reader.onerror = () => setImportError("No se pudo leer el archivo.");
    reader.readAsText(file);
    e.target.value = "";
  };

  const restaurarDePapelera = (idx) => {
    const item = papelera[idx];
    if (!item) return;
    if (item.tipo === "programa") {
      const yaExiste = proyectos.some(p=>p.id===item.programa.id);
      if (yaExiste) { alert("Ya existe un programa con ese ID. Renombra el actual antes de restaurar."); return; }
      saveProyectos([...proyectos, item.programa]);
    } else if (item.tipo === "diagnostico") {
      const prog = proyectos.find(p=>p.id===item.programaId);
      if (!prog) { alert(`El programa "${item.programaNombre}" ya no existe. Restáuralo primero.`); return; }
      const updated = proyectos.map(p=>p.id===item.programaId
        ? {...p, diagnosticos:[...(p.diagnosticos||[]).filter(d=>d.id!==item.diagnostico.id), item.diagnostico]}
        : p);
      saveProyectos(updated);
      if (proyectoActivo?.id===item.programaId) setProyectoActivo(updated.find(p=>p.id===item.programaId));
    }
    const nueva = papelera.filter((_,i)=>i!==idx);
    setPapelera(nueva);
    try { localStorage.setItem("papelera-v1", JSON.stringify(nueva)); } catch(e) {}
    sbSet("papelera-v1", nueva).catch(()=>{});
    alert("✓ Restaurado correctamente.");
  };

  const vaciarPapelera = () => {
    if (!window.confirm("¿Vaciar la papelera permanentemente? Esta acción no se puede deshacer.")) return;
    setPapelera([]);
    try { localStorage.removeItem("papelera-v1"); } catch(e) {}
    sbSet("papelera-v1", []).catch(()=>{});
  };

  // ── Centro de Descargas: volver a generar y descargar un documento del historial ───
  const abrirCentroDescargas = () => {
    setHistorialDescargas(leerHistorialDescargas());
    setShowCentroDescargas(true);
  };

  const volverADescargar = async (entry) => {
    setRedescargando(entry.id);
    try {
      const prog = proyectos.find(p => p.id === entry.programaId);
      if (!prog) { alert(`El programa "${entry.programaNombre||""}" ya no existe.`); return; }

      if (entry.tipo === "dashboard") {
        // El dashboard depende de mucho estado interno de la vista — llevamos al usuario directo a generarlo de nuevo
        setProyectoActivo(prog); setDiagActivo(null); setShowCentroDescargas(false);
        return;
      }

      const ds = prog.diagnosticos||[];
      const diagEntrada = ds.find(d => d.id===entry.diagId && d.tipo==="entrada")
        || mejorDiagnostico(ds.filter(d => d.infoGeneral?.empresa===entry.empresa && d.tipo==="entrada"));
      if (!diagEntrada && entry.tipo!=="final") { alert(`El diagnóstico de "${entry.empresa}" ya no existe (pudo haber sido eliminado).`); return; }

      let html, tipo = entry.tipo;
      if (tipo === "mentoria") {
        html = buildFichaMentorHTML(dims, diagEntrada.infoGeneral||{}, diagEntrada.datosEntrada||{}, diagEntrada.indicadoresEntrada||{}, prog, null, null, null, null);
      } else if (tipo === "inicial") {
        html = buildFichaIndividualHTML(dims, diagEntrada.infoGeneral||{}, diagEntrada.datosEntrada||{}, diagEntrada.indicadoresEntrada||{}, prog, false);
      } else if (tipo === "final") {
        const diagFinal = ds.find(d => d.id===entry.diagId && d.tipo==="salida")
          || mejorDiagnostico(ds.filter(d => d.infoGeneral?.empresa===entry.empresa && d.tipo==="salida"));
        if (!diagFinal) { alert(`El diagnóstico final de "${entry.empresa}" ya no existe.`); return; }
        const datosF = Object.keys(diagFinal.datosSalida||{}).length>0 ? diagFinal.datosSalida : (diagFinal.datosEntrada||{});
        const indsF  = Object.keys(diagFinal.indicadoresSalida||{}).length>0 ? diagFinal.indicadoresSalida : (diagFinal.indicadoresEntrada||{});
        html = buildFichaIndividualHTML(dims, diagFinal.infoGeneral||{}, datosF, indsF, prog, true);
      } else if (tipo === "comparativo") {
        const diagFinal = mejorDiagnostico(ds.filter(d => d.infoGeneral?.empresa===entry.empresa && d.tipo==="salida"));
        if (!diagFinal) { alert(`Ya no existe un diagnóstico final de "${entry.empresa}" para generar el comparativo.`); return; }
        html = buildComparativoHTML(dims, diagEntrada.infoGeneral||{}, diagEntrada.datosEntrada||{}, diagFinal.datosSalida||diagFinal.datosEntrada||{}, diagEntrada.indicadoresEntrada||{}, diagFinal.indicadoresSalida||diagFinal.indicadoresEntrada||{}, prog);
      } else {
        alert("Tipo de documento no reconocido."); return;
      }
      await descargarFichaPDF(html, { tipo, empresa: entry.empresa, programaId: prog.id, programaNombre: prog.nombre, diagId: diagEntrada?.id });
      setHistorialDescargas(leerHistorialDescargas());
    } catch(err) {
      alert("Error al regenerar el documento: " + err.message);
    } finally {
      setRedescargando(null);
    }
  };

  if(!logueado) return <PantallaLogin proyectos={proyectos} cargando={cargando} onOk={()=>setLogueado(true)} onOkExterno={(prog)=>{ setEsExterno(prog.id); setProyectoActivo(prog); try{localStorage.setItem("cidere_externo_programa_id",prog.id);}catch(e){}; setLogueado(true); }}/>;
  if(cargando) return <div style={{minHeight:"100vh",display:"flex",alignItems:"center",justifyContent:"center",background:C.fondo,color:C.gris}}>Cargando…</div>;

  return (
    <div style={{ minHeight:"100vh",display:"flex",flexDirection:"column",background:C.fondo,fontFamily:"'Segoe UI',system-ui,sans-serif",color:C.oscuro }}>
      {showNombrePrompt && (
        <Modal onClose={()=>{ setMiNombre("Anónimo"); try{localStorage.setItem("cidere_user_name","Anónimo");}catch(e){}; setShowNombrePrompt(false); }} width={400}>
          <h2 style={{ fontSize:19, fontWeight:800, color:C.oscuro, margin:"0 0 6px 0" }}>¿Quién eres?</h2>
          <p style={{ fontSize:13, color:C.gris, margin:"0 0 18px 0" }}>Escribe tu nombre y apellido. Se usará para saber quién más está activo en la plataforma, y para completar automáticamente el campo "Consultor/a" en los diagnósticos que registres.</p>
          <input autoFocus value={miNombre} onChange={e=>setMiNombre(e.target.value)}
            onKeyDown={e=>{ if(e.key==="Enter" && miNombre.trim()){ try{localStorage.setItem("cidere_user_name",miNombre.trim());}catch(err){}; setMiNombre(miNombre.trim()); setShowNombrePrompt(false); } }}
            placeholder="Ej: Maithe Soto, Carola Fredes…"
            style={{ width:"100%", padding:"11px 14px", background:C.fondo, border:`1.5px solid ${C.azul}`, borderRadius:8, color:C.oscuro, fontSize:14, outline:"none", boxSizing:"border-box", marginBottom:16 }}/>
          <div style={{ display:"flex", gap:10 }}>
            <button onClick={()=>{ setMiNombre("Anónimo"); try{localStorage.setItem("cidere_user_name","Anónimo");}catch(e){}; setShowNombrePrompt(false); }}
              style={{ flex:1, padding:"10px", border:`1px solid ${C.borde}`, borderRadius:8, background:"transparent", color:C.gris, cursor:"pointer", fontSize:13 }}>Omitir</button>
            <button onClick={()=>{ if(!miNombre.trim())return; try{localStorage.setItem("cidere_user_name",miNombre.trim());}catch(e){}; setMiNombre(miNombre.trim()); setShowNombrePrompt(false); }}
              style={{ flex:2, padding:"10px", background:`linear-gradient(135deg,${C.verde},${C.azul})`, border:"none", borderRadius:8, color:"#fff", fontWeight:700, cursor:"pointer", fontSize:13 }}>Continuar</button>
          </div>
        </Modal>
      )}
      {/* HEADER OSCURO */}
      <div style={{ background:C.headerBg,borderBottom:`1px solid ${C.headerBd}`,padding:"0 24px",height:84,display:"flex",alignItems:"center",justifyContent:"space-between",flexShrink:0,position:"sticky",top:0,zIndex:200 }}>
        <div style={{ display:"flex",alignItems:"center",gap:16,cursor:"pointer" }} onClick={()=>{setProyectoActivo(null);setDiagActivo(null);}}>
          <LogoCidere height={70} />
          {proyectoActivo && (
            <>
              <span style={{ color:"rgba(255,255,255,0.25)",fontSize:18 }}>›</span>
              {proyectoActivo.logoUrl && (
                <>
                  <div style={{ width:1, height:24, background:"rgba(255,255,255,0.2)" }}/>
                  <img src={proyectoActivo.logoUrl} alt={proyectoActivo.nombre} style={{ height:28, objectFit:"contain", background:"rgba(255,255,255,0.92)", borderRadius:6, padding:"2px 8px" }}/>
                </>
              )}
              <span style={{ fontSize:13,fontWeight:700,color:"rgba(255,255,255,0.85)" }}>{proyectoActivo.nombre}</span>
              {diagActivo && (
                <>
                  <span style={{ color:"rgba(255,255,255,0.25)",fontSize:18 }}>›</span>
                  <span style={{ fontSize:12,color:"rgba(255,255,255,0.55)" }}>{diagActivo.diag?.infoGeneral?.empresa||"Nuevo diagnóstico"}</span>
                </>
              )}
            </>
          )}
        </div>
        <div style={{ display:"flex",alignItems:"center",gap:10 }}>
          {/* Indicador de sincronización */}
          {syncStatus==="saving" && (
            <div style={{display:"flex",alignItems:"center",gap:6,padding:"5px 11px",background:"rgba(255,255,255,0.08)",borderRadius:8,fontSize:11,color:"rgba(255,255,255,0.65)"}}>
              <div style={{width:7,height:7,borderRadius:"50%",background:"#F0C040"}}/>
              Guardando…
            </div>
          )}
          {syncStatus==="ok" && (
            <div style={{display:"flex",alignItems:"center",gap:6,padding:"5px 11px",background:"rgba(255,255,255,0.05)",borderRadius:8,fontSize:11,color:"rgba(255,255,255,0.4)"}}>
              <div style={{width:7,height:7,borderRadius:"50%",background:"#3BAD8A"}}/>
              Sincronizado
            </div>
          )}
          {syncStatus==="error" && (
            <div title={syncError} style={{display:"flex",alignItems:"center",gap:6,padding:"5px 11px",background:"rgba(231,76,60,0.2)",border:"1px solid rgba(231,76,60,0.35)",borderRadius:8,fontSize:11,color:"#FF8A80",cursor:"help"}}>
              <div style={{width:7,height:7,borderRadius:"50%",background:"#E74C3C"}}/>
              ⚠ Sin sincronizar
            </div>
          )}
          {/* Presencia: quién más está activo ahora mismo */}
          {presentes.length > 0 && (
            <div style={{ position:"relative" }}>
              <div onClick={()=>setShowPresenciaPanel(v=>!v)}
                style={{display:"flex",alignItems:"center",gap:7,padding:"5px 11px",background:showPresenciaPanel?"rgba(255,255,255,0.12)":"rgba(255,255,255,0.05)",borderRadius:8,cursor:"pointer"}}>
                <div style={{display:"flex"}}>
                  {presentes.slice(0,4).map((p,i)=>(
                    <div key={p.id} style={{ width:20,height:20,borderRadius:"50%",background:`linear-gradient(135deg,${C.verde},${C.azul})`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:9,fontWeight:800,color:"#fff",border:"2px solid "+C.headerBg,marginLeft:i>0?-7:0 }}>
                      {(p.nombre||"?").trim().charAt(0).toUpperCase()}
                    </div>
                  ))}
                  {presentes.length>4 && (
                    <div style={{ width:20,height:20,borderRadius:"50%",background:"rgba(255,255,255,0.2)",display:"flex",alignItems:"center",justifyContent:"center",fontSize:8,fontWeight:800,color:"#fff",border:"2px solid "+C.headerBg,marginLeft:-7 }}>
                      +{presentes.length-4}
                    </div>
                  )}
                </div>
                <span style={{ fontSize:11, color:"rgba(255,255,255,0.55)" }}>{presentes.length} activo{presentes.length!==1?"s":""}</span>
              </div>
              {showPresenciaPanel && (
                <div style={{position:"fixed",inset:0,zIndex:999}} onClick={()=>setShowPresenciaPanel(false)}>
                  <div style={{position:"absolute",top:70,right:24,background:"#fff",borderRadius:12,boxShadow:"0 12px 40px rgba(0,0,0,0.25)",width:300,maxHeight:360,overflowY:"auto",padding:8}} onClick={e=>e.stopPropagation()}>
                    <div style={{fontSize:10,color:"#8A9BB0",textTransform:"uppercase",letterSpacing:1,fontWeight:700,padding:"8px 10px 4px 10px"}}>Activos ahora ({presentes.length})</div>
                    {presentes.map(p=>(
                      <div key={p.id} style={{display:"flex",alignItems:"flex-start",gap:9,padding:"8px 10px",borderRadius:8}}>
                        <div style={{ width:26,height:26,borderRadius:"50%",background:`linear-gradient(135deg,${C.verde},${C.azul})`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:11,fontWeight:800,color:"#fff",flexShrink:0 }}>
                          {(p.nombre||"?").trim().charAt(0).toUpperCase()}
                        </div>
                        <div style={{minWidth:0}}>
                          <div style={{fontSize:12.5,fontWeight:700,color:"#1C2B3A"}}>{p.nombre||"—"}</div>
                          <div style={{fontSize:11.5,color:p.actividad?"#16A085":"#A0B0C0",marginTop:1}}>{p.actividad || "Sin actividad activa"}</div>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>
          )}
          {/* Modo mantenimiento — solo visible para el administrador */}
          {esExterno ? (
            <div style={{ display:"flex", alignItems:"center", gap:8, padding:"7px 12px", background:"rgba(255,255,255,0.08)", border:"1px solid rgba(255,255,255,0.15)", borderRadius:8 }}>
              <span style={{ fontSize:12, color:"rgba(255,255,255,0.8)", fontWeight:600 }}>🔒 Acceso externo</span>
              <button onClick={salirExterno} style={{ padding:"3px 9px", background:"rgba(255,255,255,0.12)", border:"none", borderRadius:6, color:"#fff", fontSize:11, fontWeight:700, cursor:"pointer" }}>Salir</button>
            </div>
          ) : esAdmin ? (
            <>
              <button onClick={toggleMantenimiento}
                title={mantenimientoActivo ? `Activado por ${mantenimiento?.activadoPor||"—"} · se apaga solo a las ${new Date(mantenimiento?.expiraEn).toLocaleTimeString("es-CL",{hour:"2-digit",minute:"2-digit"})}` : "Activar modo mantenimiento"}
                style={{ display:"flex",alignItems:"center",gap:6,padding:"7px 12px",background:mantenimientoActivo?"#E8A020":"rgba(255,255,255,0.08)",border:mantenimientoActivo?"none":"1px solid rgba(255,255,255,0.15)",borderRadius:8,color:mantenimientoActivo?"#1C2B3A":"rgba(255,255,255,0.8)",fontSize:12,cursor:"pointer",fontWeight:700 }}>
                🔧 {mantenimientoActivo ? "Mantenimiento ON" : "Modo mantenimiento"}
              </button>
              <button onClick={salirAdmin} title="Salir del modo administrador"
                style={{ padding:"7px 12px",background:"rgba(255,255,255,0.08)",border:"1px solid rgba(255,255,255,0.15)",borderRadius:8,color:"rgba(255,255,255,0.7)",fontSize:12,cursor:"pointer",fontWeight:600 }}>Salir</button>
            </>
          ) : (
            <>
              <button onClick={desbloquearAdmin} title="Acceso administrador"
                style={{ padding:"7px 9px",background:"transparent",border:"none",color:"rgba(255,255,255,0.25)",fontSize:13,cursor:"pointer" }}>🔧</button>
              <button onClick={desbloquearExterno} title="Acceso externo (solo lectura)"
                style={{ padding:"7px 9px",background:"transparent",border:"none",color:"rgba(255,255,255,0.25)",fontSize:13,cursor:"pointer" }}>🔒</button>
            </>
          )}
          {esAdmin && (
            <>
              <button onClick={abrirCentroDescargas} style={{ padding:"7px 14px",background:"rgba(255,255,255,0.08)",border:"1px solid rgba(255,255,255,0.15)",borderRadius:8,color:"rgba(255,255,255,0.8)",fontSize:12,cursor:"pointer",fontWeight:600,position:"relative" }}>
                🗂 Descargas{historialDescargas.length>0?<span style={{position:"absolute",top:-5,right:-5,background:C.azul,color:"#fff",borderRadius:"50%",width:16,height:16,fontSize:9,display:"flex",alignItems:"center",justifyContent:"center",fontWeight:800}}>{historialDescargas.length>9?"9+":historialDescargas.length}</span>:null}
              </button>
              <button onClick={()=>setShowPapelera(true)} style={{ padding:"7px 14px",background:"rgba(255,255,255,0.08)",border:"1px solid rgba(255,255,255,0.15)",borderRadius:8,color:"rgba(255,255,255,0.8)",fontSize:12,cursor:"pointer",fontWeight:600,position:"relative" }}>
                🗑 Papelera{papelera.length>0?<span style={{position:"absolute",top:-5,right:-5,background:"#E74C3C",color:"#fff",borderRadius:"50%",width:16,height:16,fontSize:9,display:"flex",alignItems:"center",justifyContent:"center",fontWeight:800}}>{papelera.length}</span>:null}
              </button>
              <button onClick={()=>{setShowBackup(true);setImportError("");}} style={{ padding:"7px 14px",background:"rgba(255,255,255,0.08)",border:"1px solid rgba(255,255,255,0.15)",borderRadius:8,color:"rgba(255,255,255,0.8)",fontSize:12,cursor:"pointer",fontWeight:600 }}>💾 Backup</button>
              {proyectoActivo && <button onClick={()=>setShowBaseEmpresas(true)} title={`Base de empresas de ${proyectoActivo.nombre}`} style={{ padding:"7px 14px",background:"rgba(255,255,255,0.08)",border:"1px solid rgba(255,255,255,0.15)",borderRadius:8,color:"rgba(255,255,255,0.8)",fontSize:12,cursor:"pointer",fontWeight:600 }}>🏢 Base de Empresas</button>}
            </>
          )}
          <div style={{ width:30,height:30,borderRadius:"50%",background:`linear-gradient(135deg,${C.verde},${C.azul})`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:13,fontWeight:700,color:"#fff" }}>C</div>
        </div>
        {showCentroDescargas && (
          <div style={{position:"fixed",inset:0,background:"rgba(10,20,30,0.75)",zIndex:1000,display:"flex",alignItems:"center",justifyContent:"center",padding:16}} onClick={()=>setShowCentroDescargas(false)}>
            <div style={{background:"#fff",borderRadius:16,padding:0,width:"100%",maxWidth:640,maxHeight:"80vh",boxShadow:"0 24px 72px rgba(0,0,0,0.3)",display:"flex",flexDirection:"column",overflow:"hidden"}} onClick={e=>e.stopPropagation()}>
              <div style={{padding:"18px 24px",borderBottom:"1px solid #EEF3F8",display:"flex",justifyContent:"space-between",alignItems:"center",flexShrink:0}}>
                <div>
                  <h2 style={{fontSize:18,fontWeight:800,color:"#1C2B3A",margin:0}}>🗂 Centro de Descargas</h2>
                  <p style={{fontSize:12,color:"#637D92",margin:"3px 0 0 0"}}>Fichas y reportes generados recientemente — vuelve a descargarlos sin buscar la empresa de nuevo.</p>
                </div>
                <button onClick={()=>setShowCentroDescargas(false)} style={{padding:"7px 12px",border:"1px solid #DDE6EF",borderRadius:8,background:"transparent",color:"#637D92",fontSize:12,cursor:"pointer"}}>Cerrar</button>
              </div>
              <div style={{overflowY:"auto",flex:1,padding:"12px 16px"}}>
                {historialDescargas.length===0 ? (
                  <div style={{textAlign:"center",padding:"40px 20px",color:"#A0B0C0"}}>
                    <div style={{fontSize:40,marginBottom:10}}>🗂</div>
                    <div style={{fontSize:14,fontWeight:600}}>Aún no has generado ninguna descarga</div>
                    <div style={{fontSize:12,marginTop:4}}>Las fichas y reportes que descargues aparecerán aquí para acceso rápido</div>
                  </div>
                ) : historialDescargas.map(entry => {
                  const iconos = { mentoria:"📋", inicial:"📄", final:"📊", comparativo:"📈", dashboard:"🗺" };
                  const etiquetas = { mentoria:"Ficha Mentoría", inicial:"Ficha Diagnóstico Inicial", final:"Ficha Diagnóstico Final", comparativo:"Ficha Comparativa", dashboard:"Dashboard del Programa" };
                  const fecha = new Date(entry.fecha).toLocaleDateString("es-CL",{day:"2-digit",month:"short",year:"numeric",hour:"2-digit",minute:"2-digit"});
                  return (
                    <div key={entry.id} style={{display:"flex",alignItems:"center",gap:12,padding:"12px 14px",background:"#FAFBFC",borderRadius:10,marginBottom:8,border:"1px solid #EEF3F8"}}>
                      <div style={{width:40,height:40,borderRadius:10,background:"#EAF1FA",display:"flex",alignItems:"center",justifyContent:"center",fontSize:18,flexShrink:0}}>
                        {iconos[entry.tipo]||"📄"}
                      </div>
                      <div style={{flex:1,minWidth:0}}>
                        <div style={{fontSize:13,fontWeight:700,color:"#1C2B3A",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{entry.empresa}</div>
                        <div style={{fontSize:11,color:"#637D92",marginTop:2}}>{etiquetas[entry.tipo]||entry.tipo} · {entry.programaNombre}</div>
                        <div style={{fontSize:10,color:"#A0B0C0",marginTop:2}}>Generado {fecha}</div>
                      </div>
                      <button onClick={()=>volverADescargar(entry)} disabled={redescargando===entry.id}
                        style={{padding:"8px 14px",background:redescargando===entry.id?"#C8CDD4":"linear-gradient(135deg,#3BAD8A,#2A9070)",border:"none",borderRadius:8,color:"#fff",fontSize:12,fontWeight:700,cursor:redescargando===entry.id?"wait":"pointer",flexShrink:0,whiteSpace:"nowrap"}}>
                        {redescargando===entry.id ? "Generando…" : (entry.tipo==="dashboard" ? "Ir al programa" : "⬇ Descargar")}
                      </button>
                    </div>
                  );
                })}
              </div>
            </div>
          </div>
        )}
        {showPapelera && (
          <div style={{position:"fixed",inset:0,background:"rgba(10,20,30,0.75)",zIndex:1000,display:"flex",alignItems:"center",justifyContent:"center",padding:16}} onClick={()=>setShowPapelera(false)}>
            <div style={{background:"#fff",borderRadius:16,padding:0,width:"100%",maxWidth:620,maxHeight:"80vh",boxShadow:"0 24px 72px rgba(0,0,0,0.3)",display:"flex",flexDirection:"column",overflow:"hidden"}} onClick={e=>e.stopPropagation()}>
              {/* Header */}
              <div style={{padding:"18px 24px",borderBottom:"1px solid #EEF3F8",display:"flex",justifyContent:"space-between",alignItems:"center",flexShrink:0}}>
                <div>
                  <h2 style={{fontSize:18,fontWeight:800,color:"#1C2B3A",margin:0}}>🗑 Papelera</h2>
                  <p style={{fontSize:12,color:"#637D92",margin:"3px 0 0 0"}}>Aquí puedes recuperar diagnósticos o programas eliminados recientemente.</p>
                </div>
                <div style={{display:"flex",gap:8}}>
                  {papelera.length>0 && <button onClick={vaciarPapelera} style={{padding:"7px 12px",border:"1px solid #fcc",borderRadius:8,background:"#fff5f5",color:"#E74C3C",fontSize:12,cursor:"pointer",fontWeight:600}}>Vaciar papelera</button>}
                  <button onClick={()=>setShowPapelera(false)} style={{padding:"7px 12px",border:"1px solid #DDE6EF",borderRadius:8,background:"transparent",color:"#637D92",fontSize:12,cursor:"pointer"}}>Cerrar</button>
                </div>
              </div>
              {/* Lista */}
              <div style={{overflowY:"auto",flex:1,padding:"12px 16px"}}>
                {papelera.length===0 ? (
                  <div style={{textAlign:"center",padding:"40px 20px",color:"#A0B0C0"}}>
                    <div style={{fontSize:40,marginBottom:10}}>🗑</div>
                    <div style={{fontSize:14,fontWeight:600}}>La papelera está vacía</div>
                    <div style={{fontSize:12,marginTop:4}}>Los diagnósticos y programas eliminados aparecerán aquí</div>
                  </div>
                ) : papelera.map((item,idx) => {
                  const esDiag = item.tipo==="diagnostico";
                  const nombre = esDiag ? (item.diagnostico?.infoGeneral?.empresa||"Sin nombre") : (item.programa?.nombre||"Sin nombre");
                  const subtitulo = esDiag ? `Diagnóstico ${item.diagnostico?.tipo==="salida"?"final":"inicial"} · ${item.programaNombre}` : `Programa · ${(item.programa?.diagnosticos||[]).length} diagnóstico(s)`;
                  const fecha = new Date(item._eliminadoEn).toLocaleDateString("es-CL",{day:"2-digit",month:"short",year:"numeric",hour:"2-digit",minute:"2-digit"});
                  return (
                    <div key={idx} style={{display:"flex",alignItems:"center",gap:12,padding:"12px 14px",background:"#FAFBFC",borderRadius:10,marginBottom:8,border:"1px solid #EEF3F8"}}>
                      <div style={{width:40,height:40,borderRadius:10,background:esDiag?"#EAF1FA":"#F0EAF7",display:"flex",alignItems:"center",justifyContent:"center",fontSize:18,flexShrink:0}}>
                        {esDiag?"📋":"📁"}
                      </div>
                      <div style={{flex:1,minWidth:0}}>
                        <div style={{fontSize:13,fontWeight:700,color:"#1C2B3A",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{nombre}</div>
                        <div style={{fontSize:11,color:"#637D92",marginTop:2}}>{subtitulo}</div>
                        <div style={{fontSize:10,color:"#A0B0C0",marginTop:2}}>Eliminado el {fecha}</div>
                      </div>
                      <button onClick={()=>restaurarDePapelera(idx)} style={{padding:"8px 14px",background:"linear-gradient(135deg,#3BAD8A,#2A9070)",border:"none",borderRadius:8,color:"#fff",fontSize:12,fontWeight:700,cursor:"pointer",flexShrink:0}}>
                        ↩ Restaurar
                      </button>
                    </div>
                  );
                })}
              </div>
            </div>
          </div>
        )}
        {showBackup && (
          <div style={{position:"fixed",inset:0,background:"rgba(10,20,30,0.75)",zIndex:1000,display:"flex",alignItems:"center",justifyContent:"center",padding:16}} onClick={()=>setShowBackup(false)}>
            <div style={{background:"#fff",borderRadius:16,padding:28,width:"100%",maxWidth:420,boxShadow:"0 24px 72px rgba(0,0,0,0.3)"}} onClick={e=>e.stopPropagation()}>
              <div style={{fontSize:11,color:"#637D92",textTransform:"uppercase",letterSpacing:1,marginBottom:4}}>Gestión de datos</div>
              <h2 style={{fontSize:18,fontWeight:800,color:"#1C2B3A",margin:"0 0 6px 0"}}>Backup</h2>
              <p style={{fontSize:13,color:"#637D92",margin:"0 0 20px 0"}}>Exporta toda la información como respaldo, o importa un backup previo para restaurar tus datos.</p>
              <div style={{display:"flex",flexDirection:"column",gap:10}}>
                <button onClick={exportarBackup} style={{padding:"12px 16px",background:"linear-gradient(135deg,#2B7BBF,#1A5A9A)",border:"none",borderRadius:10,color:"#fff",fontSize:14,fontWeight:700,cursor:"pointer",textAlign:"left"}}>
                  ⬇ Exportar backup
                  <div style={{fontSize:11,fontWeight:400,opacity:0.8,marginTop:2}}>Descarga un archivo .json con todos tus programas y diagnósticos</div>
                </button>
                <label style={{padding:"12px 16px",background:"#F5F7FA",border:"2px dashed #DDE6EF",borderRadius:10,color:"#1C2B3A",fontSize:14,fontWeight:700,cursor:"pointer",display:"block"}}>
                  ⬆ Importar backup
                  <div style={{fontSize:11,fontWeight:400,color:"#637D92",marginTop:2}}>Selecciona un archivo .json exportado anteriormente</div>
                  <input type="file" accept=".json" style={{display:"none"}} onChange={importarBackup}/>
                </label>
                {importError && <div style={{padding:"10px 14px",background:"#FFF0F0",border:"1px solid #fcc",borderRadius:8,color:"#E74C3C",fontSize:12}}>{importError}</div>}
              </div>
              <button onClick={()=>setShowBackup(false)} style={{marginTop:16,width:"100%",padding:"10px",border:"1px solid #DDE6EF",borderRadius:8,background:"transparent",color:"#637D92",cursor:"pointer",fontSize:13}}>Cerrar</button>
            </div>
          </div>
        )}
      </div>

      {avisoPlanilla && <div style={{ position:"fixed", bottom:24, left:24, background:avisoPlanilla.c, color:"#fff", padding:"12px 20px", borderRadius:8, fontSize:13, fontWeight:700, zIndex:900, boxShadow:"0 4px 20px rgba(0,0,0,0.2)", maxWidth:420 }}>{avisoPlanilla.msg}</div>}

      {/* BANNER MODO MANTENIMIENTO — visible para todos mientras esté activo */}
      {mantenimientoActivo && (
        <div style={{ background:"#E8A020", padding:"9px 24px", display:"flex", alignItems:"center", justifyContent:"center", gap:10, flexShrink:0, position:"sticky", top:84, zIndex:190 }}>
          <span style={{ fontSize:15 }}>🔧</span>
          <span style={{ fontSize:13, color:"#1C2B3A", fontWeight:700 }}>El sistema está siendo actualizado — por favor no guardes cambios en este momento.</span>
          <span style={{ fontSize:11.5, color:"#5A4310" }}>
            ({mantenimiento?.activadoPor||"Admin"} · finaliza automáticamente a las {new Date(mantenimiento?.expiraEn).toLocaleTimeString("es-CL",{hour:"2-digit",minute:"2-digit"})})
          </span>
          {esAdmin && <button onClick={toggleMantenimiento} style={{ marginLeft:10, padding:"4px 12px", background:"#1C2B3A", border:"none", borderRadius:6, color:"#fff", fontSize:11, fontWeight:700, cursor:"pointer" }}>Desactivar ahora</button>}
        </div>
      )}

      {/* BODY */}
      <div style={{ flex:1,display:"flex",minHeight:0,position:"relative" }}>
        {showBaseEmpresas ? (
          <PantallaBaseEmpresas onVolver={()=>setShowBaseEmpresas(false)} programaId={proyectoActivo?.configId||proyectoActivo?.id} programaNombre={proyectoActivo?.nombre}/>
        ) : (<>
        {!proyectoActivo && !esExterno && (
          <PantallaProyectos proyectos={proyectos} onSeleccionar={p=>{setProyectoActivo(p);setDiagActivo(null);}} onCrear={crearPrograma} onEditar={editarPrograma} onEliminar={eliminarPrograma}/>
        )}
        {proyectoActivo && !diagActivo && (
          <VistaPrograma programa={proyectoActivo} dims={dims} onNuevoDiag={()=>setDiagActivo({diag:null,esNuevo:true})} onAbrirDiag={d=>setDiagActivo({diag:d,esNuevo:false})} onEliminarDiag={eliminarDiag} onVolver={esExterno?salirExterno:()=>{setProyectoActivo(null);setDiagActivo(null);}} esAdmin={esAdmin} esExterno={!!esExterno} onDimsGuardados={recargarDims} onActualizarMasivo={actualizarDiagnosticosMasivo} onGuardarWebhook={guardarWebhookIndicadores}/>
        )}
        {proyectoActivo && diagActivo && !esExterno && (
          <ErrorBoundary key={diagActivo.k||diagActivo.diag?.id||"nuevo"} onVolver={()=>setDiagActivo(null)}><FormDiagnostico dims={dims} diagActual={diagActivo.diag} programa={proyectoActivo} onGuardar={guardarDiag} onVolver={()=>setDiagActivo(null)} mantenimientoActivo={mantenimientoActivo} onActividad={setMiActividad} onDimsGuardados={recargarDims} miNombre={miNombre}/></ErrorBoundary>
        )}
        </>)}
      </div>
    </div>
  );
}
