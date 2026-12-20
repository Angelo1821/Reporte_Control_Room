// =====================================================================
//  APP: conecta con Microsoft, descarga el Excel y dibuja el dashboard.
//  No necesitas editar este archivo: todo se configura en config.js
// =====================================================================
(function () {
  "use strict";
  var CFG = window.CONFIG;
  var VERDE = CFG.metaVerde || 0.7, AMBAR = CFG.metaAmbar || 0.5;
  var ESCOPOS = ["Files.Read.All"];
  var $ = function (id) { return document.getElementById(id); };
  var datos = null, fecha = null, msalApp = null, cuenta = null;
  var orden = "uso", grupoAbierto = null, grupoTendencia = Calculo.TODA, r = null;

  document.title = CFG.titulo;
  $("titulo").textContent = CFG.titulo;
  $("subtitulo").textContent = CFG.subtitulo || "";
  $("legOk").textContent = Math.round(VERDE * 100) + "% o más";
  $("legWarn").textContent = Math.round(AMBAR * 100) + "% a " + Math.round(VERDE * 100) + "%";
  $("legBad").textContent = "menos de " + Math.round(AMBAR * 100) + "%";

  // ---------- utilidades ----------
  var MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
  function pct(v) { return v == null || isNaN(v) ? "—" : Math.round(v * 100) + "%"; }
  function color(v) { return v == null ? "#555" : v >= VERDE ? "var(--ok)" : v >= AMBAR ? "var(--warn)" : "var(--bad)"; }
  function fechaTxt(iso) { return +iso.slice(8) + " de " + MESES[+iso.slice(5, 7) - 1]; }
  function horas(v) { return (Math.round(v * 10) / 10).toString().replace(".", ","); }
  function el(tag, clase, txt) {
    var e = document.createElement(tag);
    if (clase) e.className = clase;
    if (txt != null) e.textContent = txt;
    return e;
  }
  var NS = "http://www.w3.org/2000/svg";
  function svgEl(padre, tag, atrs) {
    var n = document.createElementNS(NS, tag);
    for (var k in atrs) n.setAttribute(k, atrs[k]);
    padre.appendChild(n); return n;
  }
  function estado(msg, esError) { var s = $("estado"); s.textContent = msg; s.className = "fc-estado" + (esError ? " error" : ""); }
  function ultimo(serie) { return serie[serie.length - 1] || {}; }

  // ---------- 1. Leer el Excel ----------
  function procesarBytes(bytes, origen) {
    var libro = XLSX.read(bytes, { type: "array", cellDates: false, sheets: [CFG.hoja] });
    var hoja = libro.Sheets[CFG.hoja];
    if (!hoja) throw new Error("El archivo no tiene la hoja \"" + CFG.hoja + "\".");
    var filas = XLSX.utils.sheet_to_json(hoja, { header: 1, raw: true, defval: null });
    var nuevo = Calculo.leerTurnos(filas, CFG);
    if (!nuevo.fechas.length) throw new Error("El Excel no tiene datos cargados todavía.");
    var eraUltimo = !datos || fecha === datos.fechas[datos.fechas.length - 1];
    datos = nuevo; datos.origen = origen;
    if (eraUltimo || datos.fechas.indexOf(fecha) < 0) fecha = datos.fechas[datos.fechas.length - 1];
    try { localStorage.setItem("ultimosDatos", JSON.stringify(datos)); } catch (e) { /* sin espacio */ }
    dibujar();
  }

  // ---------- 2. Microsoft (OneDrive / SharePoint) ----------
  function codificarVinculo(url) {
    return "u!" + btoa(unescape(encodeURIComponent(url))).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
  }
  function iniciarMicrosoft() {
    if (!CFG.clientId || !CFG.vinculoExcel) {
      if (!datos) estado(CFG.clientId ? "Falta pegar el vínculo del Excel en config.js." :
        "Modo práctica: toca «Abrir archivo» y elige el Excel. (Para que se actualice solo, sigue el paso 3 de la guía.)");
      return Promise.resolve();
    }
    msalApp = new msal.PublicClientApplication({
      auth: { clientId: CFG.clientId, authority: "https://login.microsoftonline.com/" + CFG.tenant, redirectUri: location.origin + location.pathname },
      cache: { cacheLocation: "localStorage" }
    });
    return msalApp.initialize()
      .then(function () { return msalApp.handleRedirectPromise(); })
      .then(function (res) {
        cuenta = (res && res.account) || msalApp.getAllAccounts()[0] || null;
        if (cuenta) { $("btnEntrar").hidden = true; return descargar(); }
        $("btnEntrar").hidden = false;
        estado("Inicia sesión con tu cuenta Microsoft para ver los datos.");
      });
  }
  function token() {
    return msalApp.acquireTokenSilent({ scopes: ESCOPOS, account: cuenta })
      .then(function (x) { return x.accessToken; })
      .catch(function () { return msalApp.acquireTokenRedirect({ scopes: ESCOPOS, account: cuenta }); });
  }
  function descargar() {
    estado("Leyendo el Excel…");
    var item;
    return token()
      .then(function (t) {
        return fetch("https://graph.microsoft.com/v1.0/shares/" + codificarVinculo(CFG.vinculoExcel) + "/driveItem", { headers: { Authorization: "Bearer " + t } });
      })
      .then(function (x) {
        if (x.status === 403 || x.status === 404) throw new Error("Tu cuenta no tiene acceso al Excel. Pide que lo compartan contigo.");
        if (!x.ok) throw new Error("Microsoft respondió con error " + x.status + ".");
        return x.json();
      })
      .then(function (i) { item = i; return fetch(i["@microsoft.graph.downloadUrl"]); })
      .then(function (x) { return x.arrayBuffer(); })
      .then(function (buf) {
        procesarBytes(buf, { tipo: "microsoft", modificado: item.lastModifiedDateTime, leido: new Date().toISOString() });
        estado("");
      })
      .catch(function (e) { estado(e.message || String(e), true); });
  }

  // ---------- 3. Dibujar todo ----------
  function dibujar() {
    if (!datos) return;
    r = Calculo.resumen(datos, fecha, CFG);
    var o = datos.origen || {};
    $("origen").textContent = o.tipo === "microsoft"
      ? "Excel actualizado " + new Date(o.modificado).toLocaleString("es", { day: "numeric", month: "short", hour: "2-digit", minute: "2-digit" }) + " · leído " + new Date(o.leido).toLocaleTimeString("es", { hour: "2-digit", minute: "2-digit" })
      : o.tipo === "archivo" ? "Archivo: " + o.nombre : "Últimos datos guardados en este teléfono";

    selectorFecha(); resumenArriba(); tarjetasGrupo(); detalleGrupo(); tendencia(); ranking(); paradas();
  }

  function selectorFecha() {
    var s = $("fecha"), fs = datos.fechas;
    s.min = fs[0]; s.max = fs[fs.length - 1]; s.value = fecha;
    var i = fs.indexOf(fecha);
    $("diaAntes").disabled = i <= 0; $("diaDespues").disabled = i >= fs.length - 1;
  }

  function resumenArriba() {
    var t = ultimo(r.total.serie);
    var lede = $("lede"); lede.textContent = "";
    function b(txt) { lede.appendChild(el("b", null, txt)); }
    function s(txt) { lede.appendChild(document.createTextNode(txt)); }
    s("El "); b(fechaTxt(fecha)); s(", la flota crítica tuvo "); b(pct(t.dm_dia)); s(" de disponibilidad mecánica y usó ");
    b(pct(t.uso_dia)); s(" de lo disponible.");
    var peor = r.grupos.filter(function (g) { return ultimo(g.serie).dm_dia != null; })
      .sort(function (a, c) { return ultimo(a.serie).dm_dia - ultimo(c.serie).dm_dia; })[0];
    if (peor) { s(" La flota más golpeada fue "); b(peor.grupo); s(", con "); b(pct(ultimo(peor.serie).dm_dia)); s(" de disponibilidad."); }

    document.querySelectorAll(".fc-ring").forEach(function (c) { anillo(c, t[c.dataset.k]); });
    delta($("deltaDm"), t.dm_dia, t.dm_mtd); delta($("deltaUso"), t.uso_dia, t.uso_mtd);
  }
  function anillo(cont, v) {
    var R = 50, C = 2 * Math.PI * R, svg = cont.querySelector("svg"), arco, val;
    if (!svg) {
      svg = svgEl(cont, "svg", { viewBox: "0 0 120 120", role: "img" });
      svgEl(svg, "circle", { cx: 60, cy: 60, r: R, fill: "none", stroke: "rgba(255,255,255,.08)", "stroke-width": 11 });
      arco = svgEl(svg, "circle", { cx: 60, cy: 60, r: R, fill: "none", "stroke-width": 11, "stroke-linecap": "round",
        transform: "rotate(-90 60 60)", "stroke-dasharray": C, "stroke-dashoffset": C, "class": "arco" });
      val = el("div", "fc-ring-val"); cont.appendChild(val);
      void arco.getBoundingClientRect();
    }
    arco = svg.querySelector(".arco"); val = cont.querySelector(".fc-ring-val");
    arco.style.stroke = color(v);
    arco.setAttribute("stroke-dashoffset", C * (1 - Math.max(0, Math.min(1, v || 0))));
    val.textContent = pct(v); svg.setAttribute("aria-label", pct(v));
  }
  function delta(cont, dia, mes) {
    cont.textContent = "";
    if (dia == null || mes == null) { cont.textContent = "—"; return; }
    var d = Math.round((dia - mes) * 100);
    cont.appendChild(el("span", d >= 0 ? "fc-up" : "fc-down", (d >= 0 ? "▲ +" : "▼ ") + d + " pts"));
    cont.appendChild(document.createTextNode(" vs. mes"));
  }

  function filaBarra(etiqueta, v, mes, colorBarra) {
    var fila = el("div", "fc-bar-row");
    fila.appendChild(el("span", "lbl", etiqueta));
    var pista = el("div", "fc-track"), relleno = el("div", "fc-fill");
    relleno.style.width = Math.max(0, Math.min(1, v || 0)) * 100 + "%"; relleno.style.background = colorBarra;
    pista.appendChild(relleno);
    if (mes != null) { var t = el("div", "fc-tick"); t.style.left = "calc(" + Math.min(1, mes) * 100 + "% - 1px)"; t.title = "Mes: " + pct(mes); pista.appendChild(t); }
    fila.appendChild(pista);
    fila.appendChild(el("span", "val", pct(v)));
    return fila;
  }

  function tarjetasGrupo() {
    var cont = $("grupos"); cont.innerHTML = "";
    r.grupos.forEach(function (g) {
      var u = ultimo(g.serie);
      var c = el("button", "fc-g" + (grupoAbierto === g.grupo ? " activo" : ""));
      c.type = "button"; c.style.borderLeftColor = color(u.dm_dia);
      var cab = el("div", "fc-g-head");
      cab.appendChild(el("span", "fc-g-name", g.grupo));
      cab.appendChild(el("span", "fc-g-n", g.equipos + (g.equipos === 1 ? " equipo" : " equipos")));
      c.appendChild(cab);
      c.appendChild(filaBarra("DM", u.dm_dia, u.dm_mtd, color(u.dm_dia)));
      c.appendChild(filaBarra("Uso disp.", u.uso_dia, u.uso_mtd, "var(--uso)"));
      var pie = el("div", "fc-g-foot");
      pie.appendChild(el("span", "fc-g-mes", "Mes: DM " + pct(u.dm_mtd) + " · uso " + pct(u.uso_mtd)));
      pie.appendChild(el("span", "fc-g-ver", "Ver equipos →"));
      c.appendChild(pie);
      c.addEventListener("click", function () {
        grupoAbierto = grupoAbierto === g.grupo ? null : g.grupo;
        tarjetasGrupo(); detalleGrupo();
        if (grupoAbierto) $("detalle").scrollIntoView({ behavior: "smooth", block: "nearest" });
      });
      cont.appendChild(c);
    });
  }

  function detalleGrupo() {
    var caja = $("detalle");
    if (!grupoAbierto) { caja.hidden = true; return; }
    caja.hidden = false;
    $("detalleTitulo").textContent = "Equipos de " + grupoAbierto;
    var eqs = r.equipos.filter(function (e) { return e.grupo === grupoAbierto; })
      .sort(function (a, b) { return (a.dm_mtd == null ? 2 : a.dm_mtd) - (b.dm_mtd == null ? 2 : b.dm_mtd); });
    var masFalla = eqs.length > 1 ? eqs[0].codigo : null;
    var menosUsado = eqs.length > 1 ? eqs.slice().sort(function (a, b) { return (a.uso_mtd == null ? 2 : a.uso_mtd) - (b.uso_mtd == null ? 2 : b.uso_mtd); })[0].codigo : null;
    var cont = $("equipos"), pendientes = []; cont.innerHTML = "";
    eqs.forEach(function (e) {
      var c = el("div", "fc-eq"); c.style.borderTopColor = color(e.dm_mtd);
      var cab = el("div", "fc-eq-head"), nom = el("div");
      nom.appendChild(el("div", "fc-eq-code", e.codigo)); nom.appendChild(el("div", "fc-eq-name", e.equipo));
      cab.appendChild(nom);
      var bs = el("div", "fc-badges");
      if (e.codigo === masFalla) bs.appendChild(el("span", "fc-badge falla", "El que más falla"));
      if (e.codigo === menosUsado) bs.appendChild(el("span", "fc-badge menos", "El menos usado"));
      cab.appendChild(bs); c.appendChild(cab);
      c.appendChild(filaBarra("DM", e.dm_dia, e.dm_mtd, color(e.dm_dia)));
      c.appendChild(filaBarra("Uso disp.", e.uso_dia, e.uso_mtd, "var(--uso)"));
      c.appendChild(el("div", "fc-eq-sub", "Mes: DM " + pct(e.dm_mtd) + " · uso " + pct(e.uso_mtd) +
        (e.standby_mes > 0 ? " · stand by: " + horas(e.standby_mes) + " h" : "")));
      var chart = el("div", "fc-spark"); c.appendChild(chart);
      var pie = el("div", "fc-eq-sub", fechaTxt(fecha) + ": DM " + pct(e.dm_dia) + " · uso " +
        (e.uso_dia == null && e.standby_dia > 0 ? "stand by" : pct(e.uso_dia) + (e.standby_dia > 0 ? " (stand by " + horas(e.standby_dia) + " h)" : ""))); c.appendChild(pie);
      var stop = el("div", "fc-eq-stop");
      if (e.parada_dia > 0) { stop.appendChild(el("b", null, "Parada del día: " + horas(e.parada_dia) + " h. ")); stop.appendChild(document.createTextNode(e.comentario_dia || "Sin comentario")); }
      else stop.textContent = "Sin paradas este día.";
      c.appendChild(stop);
      cont.appendChild(c);
      pendientes.push(function () { grafica(chart, e.serie.map(function (s) { return { fecha: s.fecha, dm: s.dm, uso: s.uso }; }), {
        alto: 120, mini: true,
        alTocar: function (d) { pie.textContent = fechaTxt(d.fecha) + ": DM " + pct(d.dm) + " · uso " + pct(d.uso); }
      }); });
    });
    pendientes.forEach(function (f) { f(); });
  }

  // Gráfica de líneas (la grande y las chiquitas de cada equipo)
  function grafica(cont, filas, op) {
    cont.innerHTML = "";
    var W = Math.max(260, cont.clientWidth || 600), H = op.alto;
    var m = op.mini ? { t: 8, r: 10, b: 18, l: 10 } : { t: 12, r: 14, b: 28, l: 44 };
    var svg = svgEl(cont, "svg", { viewBox: "0 0 " + W + " " + H, height: H, role: "img", "aria-label": "Disponibilidad y uso por día" });
    var n = filas.length, pw = W - m.l - m.r, ph = H - m.t - m.b, paso = n > 1 ? pw / (n - 1) : 0;
    var pad = op.mini ? 0 : Math.min(paso * 0.3, 30);
    var X = function (i) { return n > 1 ? m.l + pad + i * (pw - 2 * pad) / (n - 1) : m.l + pw / 2; };
    var Y = function (v) { return m.t + ph - Math.max(0, Math.min(1, v)) * ph; };
    if (!op.mini) {
      [0, 0.2, 0.4, 0.6, 0.8, 1].forEach(function (v) {
        svgEl(svg, "line", { x1: m.l, x2: W - m.r, y1: Y(v), y2: Y(v), stroke: "#333" });
        svgEl(svg, "text", { x: m.l - 8, y: Y(v) + 4, "text-anchor": "end" }).textContent = Math.round(v * 100) + "%";
      });
      var cada = Math.ceil(n / Math.max(4, Math.floor(pw / 36)));
      filas.forEach(function (d, i) {
        if (i % cada === 0 || i === n - 1) svgEl(svg, "text", { x: X(i), y: H - 8, "text-anchor": "middle" }).textContent = String(+d.fecha.slice(8));
      });
    } else if (n) {
      var corto = function (f) { return (+f.slice(8)) + " " + MESES[+f.slice(5, 7) - 1].slice(0, 3); };
      svgEl(svg, "text", { x: X(0), y: H - 3, "text-anchor": "start" }).textContent = corto(filas[0].fecha);
      if (n > 1) svgEl(svg, "text", { x: X(n - 1), y: H - 3, "text-anchor": "end" }).textContent = corto(filas[n - 1].fecha);
    }
    svgEl(svg, "line", { x1: m.l, x2: W - m.r, y1: Y(VERDE), y2: Y(VERDE), stroke: "#888", "stroke-dasharray": "4 4" });
    var iSel = filas.findIndex(function (d) { return d.fecha === fecha; });
    if (iSel >= 0) svgEl(svg, "rect", { x: X(iSel) - 11, y: m.t, width: 22, height: ph, rx: 6, fill: "rgba(255,255,255,.07)" });
    [["dm", "var(--dm)"], ["uso", "var(--uso)"]].forEach(function (s) {
      var pts = [];
      filas.forEach(function (d, i) { if (d[s[0]] != null) pts.push(X(i) + "," + Y(d[s[0]])); });
      svgEl(svg, "polyline", { points: pts.join(" "), fill: "none", stroke: s[1], "stroke-width": op.mini ? 2 : 2.5, "stroke-linejoin": "round" });
      filas.forEach(function (d, i) { if (d[s[0]] != null) svgEl(svg, "circle", { cx: X(i), cy: Y(d[s[0]]), r: op.mini ? 3 : 4, fill: s[1] }); });
    });
    var guia = svgEl(svg, "line", { y1: m.t, y2: m.t + ph, stroke: "#777", visibility: "hidden" });
    var zona = svgEl(svg, "rect", { x: 0, y: 0, width: W, height: H, fill: "transparent" });
    var tip = op.tip ? el("div", "fc-tip") : null;
    if (tip) { tip.hidden = true; cont.appendChild(tip); }
    function mover(ev) {
      var caja = svg.getBoundingClientRect();
      var px = ((ev.touches ? ev.touches[0].clientX : ev.clientX) - caja.left) * W / caja.width;
      var i = 0, mejor = 1e9;
      filas.forEach(function (d, k) { var dd = Math.abs(X(k) - px); if (dd < mejor) { mejor = dd; i = k; } });
      var d = filas[i]; if (!d) return;
      guia.setAttribute("x1", X(i)); guia.setAttribute("x2", X(i)); guia.setAttribute("visibility", "visible");
      if (op.alTocar) op.alTocar(d);
      if (tip) {
        tip.textContent = ""; tip.hidden = false;
        op.tip(d).forEach(function (l, k) { tip.appendChild(el("div", k === 0 ? "t" : k === 2 ? "muted" : null, l)); });
        var left = X(i) * caja.width / W + 12;
        if (left + tip.offsetWidth > caja.width) left = X(i) * caja.width / W - tip.offsetWidth - 12;
        tip.style.left = Math.max(0, left) + "px"; tip.style.top = "6px";
      }
    }
    function salir() { guia.setAttribute("visibility", "hidden"); if (tip) tip.hidden = true; }
    zona.addEventListener("mousemove", mover); zona.addEventListener("mouseleave", salir);
    zona.addEventListener("touchstart", mover, { passive: true }); zona.addEventListener("touchmove", mover, { passive: true });
  }

  function tendencia() {
    var s = $("grupoTendencia");
    if (!s.options.length) {
      [Calculo.TODA].concat(r.grupos.map(function (g) { return g.grupo; })).forEach(function (g) {
        var op = el("option", null, g === Calculo.TODA ? "Toda la flota crítica" : g); op.value = g; s.appendChild(op);
      });
    }
    s.value = grupoTendencia;
    var g = grupoTendencia === Calculo.TODA ? r.total : r.grupos.filter(function (x) { return x.grupo === grupoTendencia; })[0] || r.total;
    grafica($("tendencia"), g.serie.map(function (d) { return { fecha: d.fecha, dm: d.dm_dia, uso: d.uso_dia, dm_mtd: d.dm_mtd, uso_mtd: d.uso_mtd }; }), {
      alto: 300,
      tip: function (d) { return [fechaTxt(d.fecha), "DM " + pct(d.dm) + " · uso " + pct(d.uso), "Mes: DM " + pct(d.dm_mtd) + " · uso " + pct(d.uso_mtd)]; }
    });
  }

  function ranking() {
    var k = orden === "dm" ? "dm_mtd" : "uso_mtd", kd = orden === "dm" ? "dm_dia" : "uso_dia";
    $("rankCab").textContent = orden === "dm" ? "Disp. mes" : "Uso mes";
    var filas = r.equipos.slice().sort(function (a, b) { return (b[k] == null ? -1 : b[k]) - (a[k] == null ? -1 : a[k]); });
    var tb = $("ranking"); tb.innerHTML = "";
    filas.forEach(function (d, i) {
      var tr = el("tr");
      tr.appendChild(el("td", "pos", String(i + 1)));
      var c = el("td", "code", d.codigo); c.title = d.equipo; tr.appendChild(c);
      tr.appendChild(el("td", "grp", d.grupo));
      var celda = el("td", "barcell"), w = el("div"); w.style.cssText = "display:grid;grid-template-columns:1fr 42px;align-items:center;gap:8px";
      var pista = el("div", "fc-track"), rel = el("div", "fc-fill");
      rel.style.width = Math.max(0, Math.min(1, d[k] || 0)) * 100 + "%"; rel.style.background = color(d[k]); pista.appendChild(rel);
      var v = el("span", "num", pct(d[k])); v.style.fontWeight = "600";
      w.appendChild(pista); w.appendChild(v); celda.appendChild(w); tr.appendChild(celda);
      tr.appendChild(el("td", "num dia", pct(d[kd])));
      tb.appendChild(tr);
    });
  }

  function paradas() {
    var cont = $("paradas"); cont.innerHTML = "";
    if (!r.paradas.length) { cont.appendChild(el("p", "fc-empty", "Ningún equipo de la flota crítica tuvo paradas este día.")); return; }
    r.paradas.forEach(function (p) {
      var it = el("div", "fc-stop-item");
      var h = el("div", "fc-stop-h"); h.style.color = p.parada >= 6 ? "var(--bad)" : p.parada >= 2 ? "var(--warn)" : "var(--fg)";
      h.appendChild(el("span", null, horas(p.parada))); h.appendChild(el("small", null, "horas"));
      var t = el("div", "fc-stop-t");
      t.appendChild(el("div", "who", p.codigo + " · " + p.equipo));
      t.appendChild(el("div", "meta", p.grupo + " · turno " + p.turno.toLowerCase()));
      t.appendChild(el("div", null, p.comentario || "Sin comentario"));
      it.appendChild(h); it.appendChild(t); cont.appendChild(it);
    });
  }

  // ---------- 4. Botones ----------
  $("btnEntrar").addEventListener("click", function () { msalApp.loginRedirect({ scopes: ESCOPOS }); });
  $("btnActualizar").addEventListener("click", function () { if (cuenta) descargar(); else $("archivo").click(); });
  $("btnArchivo").addEventListener("click", function () { $("archivo").click(); });
  $("archivo").addEventListener("change", function (ev) {
    var f = ev.target.files[0]; if (!f) return;
    estado("Leyendo " + f.name + "…");
    f.arrayBuffer().then(function (buf) { procesarBytes(buf, { tipo: "archivo", nombre: f.name }); estado(""); })
      .catch(function (e) { estado(e.message || String(e), true); });
    ev.target.value = "";
  });
  // Calendario: si eligen un día sin datos, se usa el día con datos más cercano.
  function irA(v) {
    if (!datos || !v) { if (datos) $("fecha").value = fecha; return; }
    var fs = datos.fechas, elegido = fs[0];
    fs.forEach(function (f) { if (f <= v) elegido = f; });
    fecha = elegido; dibujar();
  }
  $("fecha").addEventListener("change", function (ev) { irA(ev.target.value); });
  $("diaAntes").addEventListener("click", function () { var i = datos ? datos.fechas.indexOf(fecha) : -1; if (i > 0) irA(datos.fechas[i - 1]); });
  $("diaDespues").addEventListener("click", function () { var i = datos ? datos.fechas.indexOf(fecha) : -1; if (i >= 0 && i < datos.fechas.length - 1) irA(datos.fechas[i + 1]); });
  $("grupoTendencia").addEventListener("change", function (ev) { grupoTendencia = ev.target.value; tendencia(); });
  $("cerrarDetalle").addEventListener("click", function () { grupoAbierto = null; tarjetasGrupo(); detalleGrupo(); });
  document.querySelectorAll("[data-rank]").forEach(function (b) {
    b.addEventListener("click", function () {
      orden = b.dataset.rank;
      document.querySelectorAll("[data-rank]").forEach(function (x) { x.setAttribute("aria-pressed", String(x === b)); });
      ranking();
    });
  });
  var ancho = window.innerWidth;
  window.addEventListener("resize", function () { if (r && Math.abs(window.innerWidth - ancho) > 30) { ancho = window.innerWidth; tendencia(); detalleGrupo(); } });

  // Actualizar solo: cada X minutos y al volver a abrir la app
  setInterval(function () { if (cuenta && !document.hidden) descargar(); }, (CFG.minutosActualizacion || 5) * 60000);
  document.addEventListener("visibilitychange", function () { if (!document.hidden && cuenta) descargar(); });

  // ---------- Inicio ----------
  try {
    var guardado = JSON.parse(localStorage.getItem("ultimosDatos") || "null");
    if (guardado && guardado.turnos) {
      // Usa los grupos actuales de config.js (por si cambiaron desde que se guardaron los datos)
      var grupoDe = {};
      CFG.grupos.forEach(function (g) { g.codigos.forEach(function (c) { grupoDe[c] = g.nombre; }); });
      guardado.turnos = guardado.turnos.filter(function (x) { return grupoDe[x.codigo]; });
      guardado.turnos.forEach(function (x) { x.grupo = grupoDe[x.codigo]; });
      datos = guardado; datos.origen = { tipo: "guardado" }; fecha = datos.fechas[datos.fechas.length - 1]; dibujar(); }
  } catch (e) { /* ignorar */ }
  iniciarMicrosoft().catch(function (e) { estado(e.message || String(e), true); });
  if ("serviceWorker" in navigator) navigator.serviceWorker.register("sw.js");
})();
