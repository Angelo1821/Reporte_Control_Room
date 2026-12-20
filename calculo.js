// =====================================================================
//  CÁLCULO: lee la hoja Rep.Diario y saca disponibilidad (DM) y uso.
//  Por turno (igual que el Excel):
//    Horas de parada = suma de (Return time − Down time)
//    DM              = (H − parada) ÷ P        H = horas por turno (11), P = horas programadas (12):
//                       la hora que falta es la revisión operacional.
//    Uso disponible  = horas operadas ÷ (H − parada)   (si no hay horas disponibles, no cuenta)
//    La parada de un turno nunca cuenta más de H horas.
//    Stand by = Sí: las horas de reserva (de "Stand by inicio" a "Stand by fin";
//    si están vacías, el turno completo) cuentan para la DM pero se restan del uso:
//    uso = operadas ÷ (H − parada − horas stand by). Las horas stand by nunca pasan de H − parada − operadas.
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
    var horasProg = config.horasProgramadas || null;   // horas programadas por turno para la DM (12)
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
      for (var k = r; k < Math.min(r + 30, filas.length); k++) {
        if (k > r && texto((filas[k] || [])[COL_CODIGO])) break;
        var et = texto((filas[k] || [])[COL_ETIQUETA]).toLowerCase();
        if (et) bloque[et] = filas[k] || [];
        if (et === "operador") break;
      }
      for (var dia = 0; dia < numDias; dia++) {
        for (var t = 0; t < 2; t++) {
          var col = COL_PRIMER_TURNO + dia * 3 + t, parada = 0, comentarios = [], hayDatos = false;
          var horas = horasDe(serialAFecha(inicio + dia));
          var alta = (config.altas || {})[codigo];
          if (alta && serialAFecha(inicio + dia) < alta) continue;   // equipo nuevo: antes de su fecha de alta no cuenta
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
          var horasSB = 0;
          if (sb) {
            var base = inicio + dia;
            var vi = (bloque["stand by inicio"] || [])[col], vf = (bloque["stand by fin"] || [])[col];
            // si escribieron solo la hora (valor < 1), se le suma la fecha del turno
            function aFecha(v, porDefecto, corte) {
              var m = /^(\d{1,2}):(\d{2})$/.exec(texto(v));   // texto tipo "10:00"
              if (!esNumero(v) && m) v = (Number(m[1]) + Number(m[2] || 0) / 60) / 24;
              if (!esNumero(v)) return porDefecto;
              if (v >= 1) return v;
              // hora sola: noche 7:00-18:59 = PM y la madrugada es del día siguiente; día 0:00-6:59 = PM
              if (t === 1) { if (v > 7.01 / 24 && v < 19 / 24) v += 0.5; return base + v + (v < 19 / 24 ? 1 : 0); }
              if (v < 6.99 / 24) v += 0.5;
              return base + v;
            }
            var ini = aFecha(vi, base + (t === 0 ? 7 : 19) / 24, 12 / 24);
            var fin = aFecha(vf, base + (t === 0 ? 19 : 31) / 24, 19 / 24);
            horasSB = Math.max(0, Math.min((fin - ini) * 24, horas - Math.min(horas, parada) - (esNumero(op) ? op : 0)));
          }
          if (hayDatos && dia > ultimoDia) ultimoDia = dia;
          turnos.push({ dia: dia, fecha: serialAFecha(inicio + dia), codigo: codigo, equipo: nombre, grupo: grupoDe[codigo],
                        turno: t === 0 ? "Día" : "Noche", parada: Math.min(horas, parada),
                        operadas: esNumero(op) ? op : 0, comentario: comentarios.join(" | "), horas: horas, prog: horasProg || horas, standby: sb, horasSB: horasSB });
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
    var disp = x.horas - x.parada, dispUso = disp - (x.horasSB || 0);
    return { dm: disp / (x.prog || x.horas), uso: dispUso > 0 ? x.operadas / dispUso : null };
  }
  function indDeTurnos(lista, metodo) {
    if (metodo === "horas") {
      if (!lista.length) return { dm: null, uso: null };
      var tot = 0, disp = 0, dispUso = 0, op = 0;
      lista.forEach(function (x) {
        tot += x.prog || x.horas; disp += x.horas - x.parada;
        dispUso += x.horas - x.parada - (x.horasSB || 0); op += x.operadas;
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
      e.standby_dia = delDia.reduce(function (s, x) { return s + (x.horasSB || 0); }, 0);   // horas
      e.standby_mes = turnos.filter(function (x) { return x.codigo === c; }).reduce(function (s, x) { return s + (x.horasSB || 0); }, 0);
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
