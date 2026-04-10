/*********************************
 * Actualiza "Unicos último dato registrado"
 * desde "[Antiguos] Totales"
 *
 * - Prioridad de estados:
 *   Aprobado > Desiste > Deserta > No Seleccionado
 * - Desempate (si hay mismo estado):
 *   mayor año, y luego mayor cohorte
 * - Escribe por columna según encabezados reales,
 *   sin asumir que H:L sean contiguas.
 *********************************/

function actualizarUnicosu() {
  const NOMBRE_TOTALES = "[Antiguos] Totales";
  const NOMBRE_UNICOS  = "Unicos último dato registrado";

  // Cursos a consolidar (los encabezados deben existir en "Unicos último dato registrado")
  const CURSOS = ["Diplomado", "Curso Humanos", "Curso Pluriversos", "Curso Diseño de Mundos", "Curso Máquinas"];

  // Orden de prioridad (índice menor = mejor)
  const PRIORIDAD = ["Aprobado", "Desiste", "Deserta", "No Seleccionado"];

  // Mapea un estado a su prioridad (desconocidos al final)
  const prio = (v) => {
    const i = PRIORIDAD.indexOf(String(v || "").trim());
    return i === -1 ? Number.MAX_SAFE_INTEGER : i;
  };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shTot = ss.getSheetByName(NOMBRE_TOTALES);
  const shUni = ss.getSheetByName(NOMBRE_UNICOS);

  if (!shTot) throw new Error(`No existe la hoja "${NOMBRE_TOTALES}".`);
  if (!shUni) throw new Error(`No existe la hoja "${NOMBRE_UNICOS}".`);

  const datosTot = shTot.getDataRange().getValues();
  const datosUni = shUni.getDataRange().getValues();
  if (datosTot.length < 2 || datosUni.length < 2) {
    console.log("Sin datos suficientes para procesar.");
    return;
  }

  /*********************************
   * Índices en "[Antiguos] Totales"
   *********************************/
  const COL_DOCUMENTO_TOTALES = 1; // Columna B (0-based)
  const COL_ANIO_TOTALES      = 5; // Columna F
  const COL_COHORTE_TOTALES   = 6; // Columna G
  const COL_CURSOS_TOTALES = {
    "Diplomado": 7,               // H
    "Curso Humanos": 8,           // I
    "Curso Pluriversos": 9,       // J
    "Curso Diseño de Mundos": 10, // K
    "Curso Máquinas": 11          // L
  };

  /*********************************
   * Construir el mapa por documento
   * totalesMap[doc][curso] = { estado, anio, cohorte }
   *********************************/
  const totalesMap = {}; // { [doc]: { [curso]: {estado, anio, cohorte} } }

  // Saltar encabezado (fila 0)
  for (let r = 1; r < datosTot.length; r++) {
    const fila = datosTot[r];
    const doc = fila[COL_DOCUMENTO_TOTALES];
    const anio = fila[COL_ANIO_TOTALES];
    const cohorte = fila[COL_COHORTE_TOTALES];

    if (doc == null || doc === "") continue;
    if (!totalesMap[doc]) totalesMap[doc] = {};

    // Para cada curso, tomar estado y comparar por prioridad / recencia
    for (const curso of CURSOS) {
      const cIdx = COL_CURSOS_TOTALES[curso];
      if (typeof cIdx !== "number") continue;

      const valor = fila[cIdx];
      if (valor == null || String(valor).trim() === "") continue;

      const nuevo = {
        estado: String(valor).trim(),
        anio:   Number(anio),
        cohorte:Number(cohorte)
      };

      const actual = totalesMap[doc][curso];
      if (!actual) {
        totalesMap[doc][curso] = nuevo;
      } else {
        const pNuevo = prio(nuevo.estado);
        const pAct   = prio(actual.estado);
        if (
          pNuevo < pAct || // mejor prioridad
          (pNuevo === pAct && (
            Number(nuevo.anio) > Number(actual.anio) ||
            (Number(nuevo.anio) === Number(actual.anio) && Number(nuevo.cohorte) > Number(actual.cohorte))
          ))
        ) {
          totalesMap[doc][curso] = nuevo;
        }
      }
    }
  }

  /*********************************
   * Preparar escritura en "Unicos último dato registrado"
   *********************************/
  const headerUni = datosUni[0].map(h => String(h || "").trim());
  const idxDocUni = headerUni.indexOf("Número de documento de identidad");
  if (idxDocUni === -1) {
    throw new Error('No se encontró la columna "Número de documento de identidad" en "Unicos último dato registrado".');
  }

  // Índices de columna por curso en la hoja Unicos (pueden no ser contiguos)
  const idxCursoUni = {};
  for (const curso of CURSOS) {
    const i = headerUni.indexOf(curso);
    if (i === -1) {
      console.warn(`No se encontró la columna "${curso}" en "${NOMBRE_UNICOS}". Se omitirá su escritura.`);
    }
    idxCursoUni[curso] = i; // puede ser -1
  }

  const nFilas = datosUni.length - 1; // sin encabezado
  if (nFilas <= 0) {
    console.log("No hay filas en Unicos para actualizar.");
    return;
  }

  // Por cada curso, construimos la columna a escribir y la volcamos en su ubicación real
  for (const curso of CURSOS) {
    const colIndexUni = idxCursoUni[curso];
    if (colIndexUni === -1) continue; // no existe ese encabezado en Unicos

    // Arma la columna de salida para este curso
    const colValores = new Array(nFilas);
    for (let r = 1; r < datosUni.length; r++) {
      const docUni = datosUni[r][idxDocUni];
      const entry = docUni != null ? totalesMap[docUni] : null;
      const estado = entry && entry[curso] ? entry[curso].estado : "";
      colValores[r - 1] = [estado]; // setValues espera matriz 2D
    }

    // Escribe SOLO esta columna (fila 2 en adelante, 1 columna)
    shUni
      .getRange(2, colIndexUni + 1, nFilas, 1)
      .setValues(colValores);
  }

  console.log('Actualización completada en "Unicos último dato registrado".');
}
