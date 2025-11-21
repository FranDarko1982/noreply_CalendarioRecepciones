/*******************************************************
 * FUNCIÓN CON CONTROL DE HORARIO DE 8:00 a 21:59 ------
 *******************************************************/
function ejecutarTodoCreatio_conHorario() {
  const HORA_INICIO = 8;   // 08:00
  const HORA_FIN = 22;     // Hasta 21:59
  const DIAS_LABORALES = [1, 2, 3, 4, 5]; // Lunes a viernes

  const ahora = new Date();
  const dia = ahora.getDay();   // 0=domingo, 1=lunes, ...
  const hora = ahora.getHours();

  if (!DIAS_LABORALES.includes(dia) || hora < HORA_INICIO || hora >= HORA_FIN) {
    Logger.log("⏰ Fuera del horario permitido (de 08:00 a 21:59, lunes a viernes). No se ejecuta nada.");
    return;
  }

  Logger.log("💼 Dentro del horario laboral, ejecutando ejecutarTodoCreatio.");
  ejecutarTodoCreatio();
}


/*******************************************************
 * CREA EL TRIGGER QUE EJECUTA cada 5 minutos ----------
 *******************************************************/
function crearTriggerCada5Min_ejecutarTodoCreatio() {
  // Elimina triggers previos para esta función y evita duplicados
  const triggers = ScriptApp.getProjectTriggers();
  for (const t of triggers) {
    if (t.getHandlerFunction() === 'ejecutarTodoCreatio_conHorario') {
      ScriptApp.deleteTrigger(t);
    }
  }

  // Crea el nuevo trigger cada 5 minutos
  ScriptApp.newTrigger('ejecutarTodoCreatio_conHorario')
    .timeBased()
    .everyMinutes(5)
    .create();
}
