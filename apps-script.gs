/**
 * Varadero App - conexión con Google Sheets
 * La hoja necesita 3 pestañas con estos nombres exactos: Jugadores, Partidos y Ajustes.
 */

// Cambiá esta clave por una propia (la misma va en config.json)
const TOKEN = "CAMBIAR-POR-UNA-CLAVE";

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.token !== TOKEN) return salida({ ok: false, error: "Clave incorrecta" });
  try {
    if (p.action === "base" || p.action === "votacion") {
      // La pestaña Partidos se lee una sola vez por pedido (se vuelve a leer solo si se cerró una votación)
      const hP = SpreadsheetApp.getActive().getSheetByName("Partidos");
      let vP = hP ? hP.getDataRange().getValues() : [];
      try { if (hP && cerrarVotaciones(vP)) vP = hP.getDataRange().getValues(); } catch (err) { console.error(err); }
      if (p.action === "base") return salida(leerBase(vP));
      return salida({ ok: true, votaciones: votacionesAbiertas(vP) });
    }
    if (p.action === "add") return salida(agregarPartido(JSON.parse(p.p)));
    if (p.action === "jugador") return salida(agregarJugador(JSON.parse(p.p)));
    if (p.action === "votar") return salida(votar(JSON.parse(p.p)));
    return salida({ ok: false, error: "Acción desconocida" });
  } catch (err) {
    return salida({ ok: false, error: String((err && err.message) || err) });
  }
}

function salida(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function hoja(nombre) {
  const h = SpreadsheetApp.getActive().getSheetByName(nombre);
  if (!h) throw new Error('Falta la pestaña "' + nombre + '"');
  return h;
}

function leerBase(vP) {
  const v = hoja("Jugadores").getDataRange().getValues();
  if (v.length < 2) throw new Error("La pestaña Jugadores está vacía");
  // columnas de habilidades (y total); ORDEN solo sirve para ordenar la hoja y se ignora
  const idx = [];
  v[0].forEach(function (c, j) { const t = String(c).trim(); if (j > 0 && t && !/^orden$/i.test(t)) idx.push(j); });
  const cols = idx.map(function (j) { return String(v[0][j]).trim(); });
  const players = [];
  for (let i = 1; i < v.length; i++) {
    const nombre = String(v[i][0]).trim();
    if (!nombre) continue;
    const vals = idx.map(function (j) { return v[i][j]; });
    if (vals.some(function (x) { return x === "" || isNaN(Number(x)); })) {
      throw new Error("Fila " + (i + 1) + " (" + nombre + "): falta un valor o no es un número");
    }
    players.push({ name: nombre, v: vals.map(Number) });
  }
  const aj = {};
  const hAj = SpreadsheetApp.getActive().getSheetByName("Ajustes");
  if (hAj) {
    hAj.getDataRange().getValues().forEach(function (r) {
      if (r[0]) aj[String(r[0]).trim().toLowerCase()] = r[1];
    });
  }
  const bonus = aj["ventaja"] === undefined || aj["ventaja"] === "" ? 0.5 : Number(aj["ventaja"]);
  return {
    ok: true,
    cols: cols,
    players: players,
    fis: aj["columna_fisico"] ? String(aj["columna_fisico"]).trim() : null,
    bonus: isNaN(bonus) ? 0.5 : bonus,
    partidos: leerPartidos(vP),
    votaciones: (function () { try { return votacionesAbiertas(vP); } catch (err) { return []; } })()
  };
}

// Historial para las estadísticas. Las columnas se buscan por su encabezado:
// fecha | equipo_a | equipo_b | goles_a | goles_b | arqueros | registrado | mvp | puntajes_a | puntajes_b
function leerPartidos(v) {
  if (!v) {
    const h = SpreadsheetApp.getActive().getSheetByName("Partidos");
    if (!h) return [];
    v = h.getDataRange().getValues();
  }
  if (v.length < 2) return [];
  const enc = v[0].map(function (c) { return String(c).trim().toLowerCase(); });
  const col = function (n, def) { const i = enc.indexOf(n); return i >= 0 ? i : def; };
  const C = { f: col("fecha", 0), a: col("equipo_a", 1), b: col("equipo_b", 2), ga: col("goles_a", 3), gb: col("goles_b", 4),
    g: col("arqueros", 5), mvp: col("mvp", -1), pa: col("puntajes_a", -1), pb: col("puntajes_b", -1) };
  const cel = function (r, i) { return i >= 0 && i < r.length ? r[i] : ""; };
  const num = function (x) {
    if (x === "" || x === null) return null;
    const n = Number(String(x).replace(",", "."));
    return isNaN(n) ? null : n;
  };
  const notas = function (x, n) {
    const l = String(x || "").split(/\s*\/\s*/).map(function (t) { return num(t.trim()); });
    if (!String(x || "").trim() || l.length !== n) return null;
    return l;
  };
  const out = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i];
    if (!r[C.f]) continue;
    const a = lista(cel(r, C.a)), b = lista(cel(r, C.b));
    if (!a.length || !b.length) continue;
    let ga = num(cel(r, C.ga)), gb = num(cel(r, C.gb));
    if (ga === null || gb === null) ga = gb = null;
    out.push({
      f: fechaISO(r[C.f]), a: a, b: b, ga: ga, gb: gb,
      g: lista(cel(r, C.g) || ""), mvp: lista(cel(r, C.mvp) || ""),
      pa: notas(cel(r, C.pa), a.length), pb: notas(cel(r, C.pb), b.length)
    });
  }
  return out;
}

function fechaISO(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd");
  const s = String(v).trim();
  const m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);
  if (m) return m[3] + "-" + ("0" + m[2]).slice(-2) + "-" + ("0" + m[1]).slice(-2);
  return s;
}
function lista(s) {
  return String(s).split(/\s*[\/|]\s*/).map(function (x) { return x.trim(); }).filter(Boolean);
}
function clave(f, a, b) {
  return f + "|" + a.slice().sort().join(",") + "|" + b.slice().sort().join(",");
}

// Columnas de la pestaña Partidos: fecha | equipo_a | equipo_b | goles_a | goles_b | arqueros | registrado
function agregarPartido(o) {
  if (!o || !/^\d{4}-\d{2}-\d{2}$/.test(o.f) || !o.a || !o.b || !o.a.length || !o.b.length) {
    throw new Error("Datos del partido inválidos");
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const h = hoja("Partidos");
    const v = h.getDataRange().getValues();
    const k = clave(o.f, o.a, o.b);
    for (let i = 1; i < v.length; i++) {
      if (!v[i][0]) continue;
      if (clave(fechaISO(v[i][0]), lista(v[i][1]), lista(v[i][2])) === k) return { ok: true, dup: true };
    }
    const fila = Math.max(h.getLastRow(), 1) + 1;
    h.getRange(fila, 1).setNumberFormat("@").setValue(o.f);
    h.getRange(fila, 2, 1, 6).setValues([[o.a.join(" / "), o.b.join(" / "), "", "", (o.g || []).join(" / "), new Date()]]);
    return { ok: true, dup: false };
  } finally {
    lock.releaseLock();
  }
}

// ---------- Votación de puntajes ----------
// La votación se abre a las 23 h del día del partido (los jueves) y cierra a las 00 h del lunes siguiente,
// en la zona horaria del proyecto (Apps Script > Configuración del proyecto > Zona horaria). Cada jugador del partido
// elige su nombre y puntúa a los 10 jugadores de 1 a 5. Cada uno vota una sola vez.
// ANONIMATO: no se guarda qué votó cada uno. Mientras la votación está abierta solo se guardan,
// en las propiedades del script (no en la hoja), la suma y la cantidad de votos de cada jugador
// y la lista de quiénes ya votaron. Al cerrar se escriben en Partidos los promedios
// (puntajes_a / puntajes_b) y el MVP (promedio más alto; si hay empate, todos los empatados),
// y esos datos se borran. Si nadie votó, la fila queda igual.
// Si votan todos los jugadores del partido, se cierra en el momento con el último voto.
// Si no, se cierra sola la próxima vez que alguien abre la app después del plazo.
// Opcional: Activadores > Agregar activador > cerrarVotaciones, cada hora, para cerrarla sin esperar.
const VOTO_ABRE = "23:00";   // hora de apertura, el mismo día del partido

// Fecha y hora actual como "2026-11-20 23:15" (se compara como texto)
function ahora() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
}
// Lunes siguiente al partido (si el partido es jueves, 4 días después).
// Si el partido no fuera jueves y el lunes quedara a menos de 3 días, se pasa al lunes de la semana siguiente.
function lunesSiguiente(f) {
  const dia = new Date(f + "T12:00:00Z").getUTCDay();   // 0 domingo … 4 jueves … 6 sábado
  let n = (1 - dia + 7) % 7 || 7;
  if (n < 3) n += 7;
  return sumarDias(f, n);
}
function sumarDias(iso, n) {
  const d = new Date(iso + "T12:00:00Z");
  d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}

// Pestaña Partidos con sus columnas (por encabezado)
function tablaPartidos(v) {
  const h = hoja("Partidos");
  v = v || h.getDataRange().getValues();
  const enc = (v[0] || []).map(function (c) { return String(c).trim().toLowerCase(); });
  const C = { f: enc.indexOf("fecha"), a: enc.indexOf("equipo_a"), b: enc.indexOf("equipo_b"),
    mvp: enc.indexOf("mvp"), pa: enc.indexOf("puntajes_a"), pb: enc.indexOf("puntajes_b") };
  ["fecha", "equipo_a", "equipo_b", "mvp", "puntajes_a", "puntajes_b"].forEach(function (n) {
    if (enc.indexOf(n) < 0) throw new Error('Falta la columna "' + n + '" en la pestaña Partidos');
  });
  return { h: h, v: v, C: C };
}

// Totales anónimos de una votación: { s: {jugador: suma}, c: {jugador: cantidad}, v: [quiénes votaron] }
function claveVoto(f) { return "voto_" + f; }
function leerTotales(f) {
  const t = PropertiesService.getScriptProperties().getProperty(claveVoto(f));
  return t ? JSON.parse(t) : { s: {}, c: {}, v: [] };
}

// Estado de la fila i de Partidos: "abierta", "vencida" o "" (ya tiene puntajes o es futura)
function estadoFila(T, i, hoy) {
  const r = T.v[i];
  if (!r[T.C.f]) return "";
  if (String(r[T.C.pa]).trim() || String(r[T.C.pb]).trim()) return "";
  const f = fechaISO(r[T.C.f]);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(f)) return "";
  if (hoy < f + " " + VOTO_ABRE) return "";
  if (hoy < lunesSiguiente(f) + " 00:00") return "abierta";
  return "vencida";
}

function votacionesAbiertas(v) {
  const T = tablaPartidos(v), hoy = ahora(), out = [];
  for (let i = 1; i < T.v.length; i++) {
    if (estadoFila(T, i, hoy) !== "abierta") continue;
    const f = fechaISO(T.v[i][T.C.f]);
    const a = lista(T.v[i][T.C.a]), b = lista(T.v[i][T.C.b]);
    if (!a.length || !b.length) continue;
    out.push({ f: f, a: a, b: b, votaron: leerTotales(f).v, cierra: lunesSiguiente(f) });
  }
  return out;
}

// o = { f: "2026-11-20", v: "Juan", n: { "Juan": 4, "Pelu": 3, ... } }
function votar(o) {
  if (!o || !/^\d{4}-\d{2}-\d{2}$/.test(o.f) || !o.v || !o.n) throw new Error("Datos del voto inválidos");
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const T = tablaPartidos(), hoy = ahora();
    let fila = -1;
    for (let i = 1; i < T.v.length; i++) {
      if (T.v[i][T.C.f] && fechaISO(T.v[i][T.C.f]) === o.f) { fila = i; break; }
    }
    if (fila < 0) throw new Error("No encontré el partido de esa fecha");
    if (estadoFila(T, fila, hoy) !== "abierta") throw new Error("La votación de ese partido está cerrada");
    const jug = lista(T.v[fila][T.C.a]).concat(lista(T.v[fila][T.C.b]));
    const votante = String(o.v).trim();
    if (jug.indexOf(votante) < 0) throw new Error(votante + " no jugó ese partido");
    const notas = jug.map(function (p) {
      const x = Number(o.n[p]);
      if (!(x >= 1 && x <= 5 && Math.round(x) === x)) throw new Error("Falta el puntaje de " + p + " (de 1 a 5)");
      return x;
    });
    const t = leerTotales(o.f);
    if (t.v.indexOf(votante) >= 0) throw new Error(votante + " ya votó en esta votación");
    jug.forEach(function (p, k) { t.s[p] = (t.s[p] || 0) + notas[k]; t.c[p] = (t.c[p] || 0) + 1; });
    t.v.push(votante);
    const props = PropertiesService.getScriptProperties();
    // Si ya votaron todos los del partido, se cierra en el momento, sin esperar al plazo
    if (jug.every(function (p) { return t.v.indexOf(p) >= 0; })) {
      escribirResultado(T, fila, t);
      props.deleteProperty(claveVoto(o.f));
      return { ok: true, votaron: t.v, cerrada: true };
    }
    props.setProperty(claveVoto(o.f), JSON.stringify(t));
    return { ok: true, votaron: t.v };
  } finally {
    lock.releaseLock();
  }
}

// Escribe en la fila i de Partidos los promedios (puntajes_a / puntajes_b) y, si está vacío, el MVP.
// t = totales anónimos de la votación
function escribirResultado(T, i, t) {
  const a = lista(T.v[i][T.C.a]), b = lista(T.v[i][T.C.b]), prom = {};
  a.concat(b).forEach(function (p) { prom[p] = t.c[p] ? t.s[p] / t.c[p] : null; });
  const txt = function (eq) {
    return eq.map(function (p) { return prom[p] === null ? "-" : String(Math.round(prom[p] * 100) / 100); }).join(" / ");
  };
  // formato texto para que la hoja no convierta "3 / 4" en una fecha
  T.h.getRange(i + 1, T.C.pa + 1).setNumberFormat("@").setValue(txt(a));
  T.h.getRange(i + 1, T.C.pb + 1).setNumberFormat("@").setValue(txt(b));
  if (!String(T.v[i][T.C.mvp]).trim()) {
    const vals = Object.keys(prom).filter(function (p) { return prom[p] !== null; });
    const mx = Math.max.apply(null, vals.map(function (p) { return prom[p]; }));
    T.h.getRange(i + 1, T.C.mvp + 1).setValue(vals.filter(function (p) { return Math.abs(prom[p] - mx) < 1e-9; }).join(" / "));
  }
}

// Cierra las votaciones vencidas: escribe promedios y MVP en Partidos y borra los totales.
// v (opcional): la pestaña Partidos ya leída. Primero revisa sin bloquear si hay algo para cerrar
// (una sola lectura de las propiedades); solo si hay, bloquea y cierra. Devuelve true si cerró alguna.
function cerrarVotaciones(v) {
  if (!Array.isArray(v)) v = undefined;   // un activador le pasa su propio evento
  const props = PropertiesService.getScriptProperties();
  const pendientes = Object.keys(props.getProperties()).filter(function (k) { return k.indexOf("voto_") === 0; });
  if (!pendientes.length) return false;
  const hoy = ahora();
  const vencida = function (T) {
    for (let i = 1; i < T.v.length; i++) {
      if (estadoFila(T, i, hoy) === "vencida" && pendientes.indexOf(claveVoto(fechaISO(T.v[i][T.C.f]))) >= 0) return true;
    }
    return false;
  };
  if (!vencida(tablaPartidos(v))) return false;
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let cerro = false;
  try {
    const todas = props.getProperties();
    const T = tablaPartidos();
    for (let i = 1; i < T.v.length; i++) {
      if (estadoFila(T, i, hoy) !== "vencida") continue;
      const f = fechaISO(T.v[i][T.C.f]);
      if (!todas[claveVoto(f)]) continue;
      const t = JSON.parse(todas[claveVoto(f)]);
      if (!t.v || !t.v.length) { props.deleteProperty(claveVoto(f)); continue; }
      escribirResultado(T, i, t);
      props.deleteProperty(claveVoto(f));
      cerro = true;
    }
  } finally {
    lock.releaseLock();
  }
  return cerro;
}

// ---------- Agregar jugador desde la app ----------
// o = { n: "Nombre", v: { "ataque": 3.5, "defensa": 2.1, ... } }  (una entrada por columna de habilidad)
// Agrega una fila al final de Jugadores. La columna total se completa con una fórmula y ORDEN queda vacía.
function letraColumna(n) {
  let s = "";
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
function agregarJugador(o) {
  const nombre = String((o && o.n) || "").trim().replace(/\s+/g, " ");
  if (!nombre || nombre.length > 40) throw new Error("Falta el nombre del jugador");
  if (/[\/|]/.test(nombre)) throw new Error('El nombre no puede tener "/" ni "|"');
  if (/^citizen( \d+)?$/i.test(nombre)) throw new Error('"Citizen" está reservado para los invitados');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const h = hoja("Jugadores");
    const v = h.getDataRange().getValues();
    const enc = v[0].map(function (c) { return String(c).trim(); });
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][0]).trim().toLowerCase() === nombre.toLowerCase()) throw new Error(nombre + " ya está en la lista");
    }
    let fila = 2;
    for (let i = v.length - 1; i >= 1; i--) { if (String(v[i][0]).trim()) { fila = i + 2; break; } }
    const habil = [], valores = [];
    let total = -1;
    enc.forEach(function (c, j) {
      if (j === 0) { valores.push(nombre); return; }
      if (!c || /^orden$/i.test(c)) { valores.push(""); return; }
      if (/^total$/i.test(c)) { total = j; valores.push(""); return; }
      const crudo = o.v && o.v[c] !== undefined && o.v[c] !== null ? String(o.v[c]).trim() : "";
      const x = crudo === "" ? NaN : Number(crudo.replace(",", "."));
      if (!(x >= 1 && x <= 5)) throw new Error("El puntaje de " + c + " tiene que ser de 1 a 5");
      habil.push(j); valores.push(x);
    });
    if (total >= 0 && habil.length) {
      valores[total] = "=" + habil.map(function (j) { return letraColumna(j + 1) + fila; }).join("+");
    }
    h.getRange(fila, 1, 1, valores.length).setValues([valores]);
    return { ok: true, fila: fila, nombre: nombre };
  } finally {
    lock.releaseLock();
  }
}
