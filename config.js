// =====================================================================
//  CONFIGURACIÓN DEL DASHBOARD  (este es el ÚNICO archivo que debes editar)
//  Todo lo que está entre comillas "..." lo puedes cambiar.
// =====================================================================
 
window.CONFIG = {
 
  // Título que verán los supervisores arriba de la página
  titulo: "Disponibilidad y uso de la flota",
  subtitulo: "Control Room UG · Flota crítica",
 
  // ---- Conexión con Microsoft (pasos 3 y 4 de la guía) ----------------
  // "Id. de aplicación (cliente)" que copias de Microsoft Entra.
  // Si lo dejas vacío, la página funciona solo con el botón "Abrir archivo".
  clientId: "26f81e55-ade7-4b07-a6d2-ed5978bafab1",
 
  // "common"  = acepta cuenta personal (Outlook/Hotmail) y de empresa.
  // Para la empresa, TI te dará el "Id. de directorio (inquilino)": pégalo aquí.
  tenant: "de0b43fd-828f-4d81-a9b6-7c9f98ffe8b9",
 
  // Vínculo para compartir del Excel en OneDrive o SharePoint
  // (en Excel: Compartir > Copiar vínculo).
  vinculoExcel: "https://perilyaltd-my.sharepoint.com/:x:/g/personal/ugcontrolroom_cormidom_com/cQrRPVPFkqXiRbNBFnNRfBUKEgUDzaI3EVjDPVHt-eqLs3TQhw",
 
  // Cada cuántos minutos se vuelve a leer el Excel mientras la página está abierta
  minutosActualizacion: 5,
 
  // ---- Cómo está armado el Excel ---------------------------------------
  hoja: "Rep.Diario",
  // Horas que vale cada turno (desde diciembre 2026: 11 h, o sea 22 h por día)
  horasPorTurno: 11,
  // Horas programadas por turno para la disponibilidad (12 h; la hora que falta es la revisión operacional)
  horasProgramadas: 12,
  // Días antiguos con 12 h por turno (del 1 al 13); desde el 14 son 11 h.
  cambioHoras: { desde: "2026-12-14", antes: 12 },
 
  // Colores: verde desde metaVerde, ámbar desde metaAmbar, rojo por debajo
  metaVerde: 0.70,
  metaAmbar: 0.50,
 
  // Cómo se calcula:
  //  "horas"    = igual que la fila amarilla FLOTA CRÍTICA del Excel (suma horas)
  //  "promedio" = como el dashboard anterior (promedio de turnos y de flotas)
  metodo: "horas",
 
  // ---- Flota crítica: grupos y códigos ---------------------------------
  // Para agregar o quitar un equipo, agrega o borra su código aquí.
  grupos: [
    { nombre: "Simba",       codigos: ["SIE001", "SIE002"] },
    { nombre: "Jumbo",       codigos: ["JUE003", "JUE004", "JUE005", "JUE006", "JUE007"] },
    { nombre: "Rock Scaler", codigos: ["SCM001", "SCM003", "SCX001"] },
    { nombre: "Cabletec",    codigos: ["CAE001"] },
    { nombre: "Bolter",      codigos: ["BOM002", "BOM005", "BOM006", "BOM007"] },
    { nombre: "Scoop",       codigos: ["ULE002", "ULE003", "ULE004", "ULE007", "ULE008", "ULE009", "ULE010", "ULE011"] },
    { nombre: "Camiones",    codigos: ["UTE001", "UTE002", "UTE004", "UTE005", "UTE006", "UTE007", "UTE008", "UTE009", "UTE010"] }, // TRC002 y TRC003 fuera: no reportan nada
    { nombre: "Transmixer",  codigos: ["MIX001", "MIX002", "MIM006", "MIM007", "MIM008", "MIM009", "MIM010"] }, // MIM005 = camión de explosivos, fuera
    { nombre: "Sprayer",     codigos: ["SSX002", "SSM004", "SSM006", "SSM007"] }
  ],

  // ---- Equipos nuevos: cuentan solo desde esta fecha (año-mes-día) --------
  altas: { "MIX001": "2026-12-19", "MIX002": "2026-12-19", "SCX001": "2026-12-19" }
};
 
