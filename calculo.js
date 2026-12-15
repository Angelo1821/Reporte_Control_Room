// =====================================================================
//  CÁLCULO: lee la hoja Rep.Diario y saca disponibilidad (DM) y uso.
//  Por turno (igual que el Excel):
//    Horas de parada = suma de (Return time − Down time)
//    DM              = (H − parada) ÷ H        H = horas por turno (config.js, hoy 11)
//    Uso disponible  = horas operadas ÷ (H − parada)   (si no hay horas disponibles, no cuenta)
//    La parada de un turno nunca cuenta más de H horas.
//    Turno en "Stand by" = Sí: cuenta para la DM pero NO entra en el uso.
//  Con metodo "horas" (config.js), igual que la fila amarilla FLOTA CRÍTICA del Excel:
//    se suman las horas de todos los turnos (del día, o del mes hasta el día elegido).
//  Con metodo "promedio": día = promedio de turnos, mes = promedio de días,
//    flota crítica = promedio de flotas ponderado por número de equipos.
// =====================================================================
(function (raiz) {
  "use strict";

  var COL_CODIGO = 1, COL_NOMBRE = 2, COL_ETIQUETA = 3, COL_PRIMER_TURNO = 5;
  var TODA = "Flota crítica";

  function esNumero(v) { return typeof v === "number" && isFinite(v); }
  function texto(v) { return v == null ? "" : String(v).trim(); }
  function serialAFecha(s) { return new Date(Math.round((s - 25569) * 86400000)).toISOString().slice(0, 10); }
  function promedio(lista) {
    var n = 0, s = 0;
    lista.forEach(function (v) { if (v != null && !isNaN(v)) { s += v; n++; } });
    return n ? s / n : null;
  }

  // 1) Excel -> lista de turnos (un registro por equipo, día y turno)
  function leerTurnos(filas, config) {
    var horasBase = config.horasPorTurno || 12;
    var cambio = config.cambioHoras;   // opcional: { desde: "2026-12-15", antes: 12 }
    function horasDe(fecha) { return (cambio && cambio.desde && fecha < cambio.desde) ? cambio.antes : horasBase; }
    var grupoDe = {};
    config.grupos.forEach(function (g) { g.codigos.forEach(function (c) { grupoDe[c] = g.nombre; }); });

    var inicio = (filas[1] || [])[COL_PRIMER_TURNO];
    if (!esNumero(inicio)) throw new Error("No encontré la fecha del día 1 en la celda F2 de la hoja " + config.hoja + ".");
    inicio = Math.floor(inicio);
    var ancho = 0;
    filas.forEach(function (f) { if (f && f.length > ancho) ancho = f.length; });
    var numDias = Math.min(31, Math.floor((ancho - COL_PRIMER_TURNO + 1) / 3));

    var turnos = [], ultimoDia = -1;
    for (var r = 0; r < filas.length; r++) {
      var codigo = texto((filas[r] || [])[COL_CODIGO]);
      if (!grupoDe[codigo]) continue;
      var nombre = texto(filas[r][COL_NOMBRE]) || codigo;
      var bloque = {};
      for (var k = r; k < Math.min(r + 25, filas.length); k++) {
        if (k > r && texto((filas[k] || [])[COL_CODIGO])) break;
        var et = texto((filas[k] || [])[COL_ETIQUETA]).toLowerCase();
        if (et) bloque[et] = filas[k] || [];
        if (et === "operador") break;
      }
      for (var dia = 0; dia < numDias; dia++) {
        for (var t = 0; t < 2; t++) {
          var col = COL_PRIMER_TURNO + dia * 3 + t, parada = 0, comentarios = [], hayDatos = false;
          var horas = horasDe(serialAFecha(inicio + dia));
          for (var n = 1; n <= 5; n++) {
            var baja = (bloque["down time " + n] || [])[col], vuelta = (bloque["return time " + n] || [])[col];
            if (esNumero(baja) && esNumero(vuelta) && vuelta >= baja) {
              parada += (vuelta - baja) * 24; hayDatos = true;
              var c = texto((bloque["comentarios " + n] || [])[col]);
              if (c) comentarios.push(c);
            }
          }
          var op = (bloque["daily operating hours"] || [])[col];
          var sb = /^s/i.test(texto((bloque["stand by"] || [])[col]));
          if (esNumero(op) && op > 0) hayDatos = true;
          if (hayDatos && dia > ultimoDia) ultimoDia = dia;
          turnos.push({ dia: dia, fecha: serialAFecha(inicio + dia), codigo: codigo, equipo: nombre, grupo: grupoDe[codigo],
                        turno: t === 0 ? "Día" : "Noche", parada: Math.min(horas, parada),
                        operadas: esNumero(op) ? op : 0, comentario: comentarios.join(" | "), horas: horas, standby: sb });
        }
      }
    }
    // Solo los días hasta el último que tiene datos
    turnos = turnos.filter(function (x) { return x.dia <= ultimoDia; });
    var fechas = [];
    for (var d = 0; d <= ultimoDia; d++) fechas.push(serialAFecha(inicio + d));
    return { fechas: fechas, turnos: turnos };
  }

  function indTurno(x) {
    var disp = x.horas - x.parada;
    return { dm: disp / x.horas, uso: (!x.standby && disp > 0) ? x.operadas / disp : null };
  }
  function indDeTurnos(lista, metodo) {
    if (metodo === "horas") {
      if (!lista.length) return { dm: null, uso: null };
      var tot = 0, disp = 0, dispUso = 0, op = 0;
      lista.forEach(function (x) {
        tot += x.horas; disp += x.horas - x.parada;
        if (!x.standby) { dispUso += x.horas - x.parada; op += x.operadas; }
      });
      return { dm: disp / tot, uso: dispUso > 0 ? op / dispUso : null };
    }
    var i = lista.map(indTurno);
    return { dm: promedio(i.map(function (v) { return v.dm; })), uso: promedio(i.map(function (v) { return v.uso; })) };
  }

  // 2) Todo lo que muestra la página, para la fecha elegida
  function resumen(datos, fecha, config) {
    var metodo = config.metodo === "horas" ? "horas" : "promedio";
    var orden = config.grupos.map(function (g) { return g.nombre; });
    var fechas = datos.fechas.filter(function (f) { return f <= fecha; });
    var turnos = datos.turnos.filter(function (x) { return x.fecha <= fecha; });

    // Serie diaria de cada equipo
    var equipos = {};
    turnos.forEach(function (x) {
      var e = equipos[x.codigo] || (equipos[x.codigo] = { codigo: x.codigo, equipo: x.equipo, grupo: x.grupo, porFecha: {} });
      (e.porFecha[x.fecha] = e.porFecha[x.fecha] || []).push(x);
    });
    var listaEquipos = Object.keys(equipos).map(function (c) {
      var e = equipos[c];
      e.serie = fechas.map(function (f) { var v = indDeTurnos(e.porFecha[f] || [], metodo); return { fecha: f, dm: v.dm, uso: v.uso }; });
      var hoy = e.serie[e.serie.length - 1] || {};
      e.dm_dia = hoy.dm; e.uso_dia = hoy.uso;
      if (metodo === "horas") {
        var mes = indDeTurnos(turnos.filter(function (x) { return x.codigo === c; }), metodo);
        e.dm_mtd = mes.dm; e.uso_mtd = mes.uso;
      } else {
        e.dm_mtd = promedio(e.serie.map(function (s) { return s.dm; }));
        e.uso_mtd = promedio(e.serie.map(function (s) { return s.uso; }));
      }
      var delDia = e.porFecha[fecha] || [];
      e.parada_dia = delDia.reduce(function (s, x) { return s + x.parada; }, 0);
      e.standby_dia = delDia.filter(function (x) { return x.standby; }).length;
      e.standby_mes = turnos.filter(function (x) { return x.codigo === c && x.standby; }).length;
      e.comentario_dia = delDia.map(function (x) { return x.comentario; }).filter(Boolean).join(" | ");
      delete e.porFecha;
      return e;
    });

    // Serie diaria de cada flota y de toda la flota crítica
    var grupos = orden.map(function (g) {
      var delGrupo = turnos.filter(function (x) { return x.grupo === g; });
      var n = listaEquipos.filter(function (e) { return e.grupo === g; }).length;
      var serie = [], hist = [];
      serie = serieDe(delGrupo);
      return { grupo: g, equipos: n, serie: serie };
    }).filter(function (g) { return g.equipos > 0; });

    function serieDe(lista) {
      var out = [], hist = [];
      fechas.forEach(function (f) {
        var v = indDeTurnos(lista.filter(function (x) { return x.fecha === f; }), metodo), m;
        hist.push(v);
        if (metodo === "horas") m = indDeTurnos(lista.filter(function (x) { return x.fecha <= f; }), metodo);
        else m = { dm: promedio(hist.map(function (h) { return h.dm; })), uso: promedio(hist.map(function (h) { return h.uso; })) };
        out.push({ fecha: f, dm_dia: v.dm, uso_dia: v.uso, dm_mtd: m.dm, uso_mtd: m.uso });
      });
      return out;
    }

    function ponderado(i, k) {
      var s = 0, w = 0;
      grupos.forEach(function (g) { var v = g.serie[i][k]; if (v != null) { s += v * g.equipos; w += g.equipos; } });
      return w ? s / w : null;
    }
    var total = { grupo: TODA, equipos: listaEquipos.length, serie: metodo === "horas" ? serieDe(turnos) : fechas.map(function (f, i) {
      return { fecha: f, dm_dia: ponderado(i, "dm_dia"), uso_dia: ponderado(i, "uso_dia"), dm_mtd: ponderado(i, "dm_mtd"), uso_mtd: ponderado(i, "uso_mtd") };
    }) };

    var paradas = datos.turnos.filter(function (x) { return x.fecha === fecha && x.parada > 0; })
      .sort(function (a, b) { return b.parada - a.parada; });

    return { fecha: fecha, total: total, grupos: grupos, equipos: listaEquipos, paradas: paradas };
  }

  var api = { leerTurnos: leerTurnos, resumen: resumen, TODA: TODA };
  if (typeof module !== "undefined" && module.exports) module.exports = api; else raiz.Calculo = api;
})(this);
