import JSZip from 'jszip';

// ---------- Helpers de normalización ----------

export const normalizarCedula = (valor) => {
  if (valor === null || valor === undefined) return '';
  let s = String(valor).trim();
  // Soluciona el error donde los números de Excel se leen como "12345.0" o "12345.00"
  s = s.replace(/\.0+$/, '');
  return s.replace(/\D/g, ''); // deja solo dígitos
};

// ---------- Resolver la ruta real de la primera hoja dentro del .xlsx ----------

const resolverPrimeraHojaPath = async (zip) => {
  // 1) Leer workbook.xml para obtener el r:id de la primera hoja
  const workbookFile = zip.file('xl/workbook.xml');
  if (!workbookFile) return 'xl/worksheets/sheet1.xml'; // fallback

  const workbookXml = await workbookFile.async('text');
  const workbookDoc = new DOMParser().parseFromString(workbookXml, 'application/xml');
  const sheetNodes = workbookDoc.getElementsByTagName('sheet');
  if (sheetNodes.length === 0) return 'xl/worksheets/sheet1.xml';

  const primerSheet = sheetNodes[0];
  const rId = primerSheet.getAttribute('r:id') || primerSheet.getAttribute('r:Id');
  if (!rId) return 'xl/worksheets/sheet1.xml';

  // 2) Leer los rels para mapear el r:id al archivo físico real
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  if (!relsFile) return 'xl/worksheets/sheet1.xml';

  const relsXml = await relsFile.async('text');
  const relsDoc = new DOMParser().parseFromString(relsXml, 'application/xml');
  const relNodes = Array.from(relsDoc.getElementsByTagName('Relationship'));
  const rel = relNodes.find((r) => r.getAttribute('Id') === rId);
  if (!rel) return 'xl/worksheets/sheet1.xml';

  const target = rel.getAttribute('Target'); // ej. "worksheets/sheet2.xml" o "/xl/worksheets/sheet2.xml"
  if (!target) return 'xl/worksheets/sheet1.xml';

  // Target absoluto (empieza con "/"): ya es relativo a la raíz del paquete, se usa tal cual.
  if (target.startsWith('/')) {
    return target.slice(1);
  }
  // Target relativo: es relativo a la carpeta xl/, así que hay que anteponerla.
  return `xl/${target}`;
};

// ---------- Extraer el valor de texto de una celda (soporta shared strings e inline strings) ----------

const obtenerValorCelda = (cell, sharedStrings) => {
  const tipo = cell.getAttribute('t');

  if (tipo === 'inlineStr') {
    const isNode = cell.getElementsByTagName('is')[0];
    if (!isNode) return '';
    const tNodes = isNode.getElementsByTagName('t');
    return Array.from(tNodes).map((t) => t.textContent).join('');
  }

  const vNode = cell.getElementsByTagName('v')[0];
  if (!vNode) return '';

  if (tipo === 's') {
    return sharedStrings[parseInt(vNode.textContent, 10)] ?? '';
  }

  return vNode.textContent;
};

// ---------- Lectura de una columna específica de un .xlsx (vía JSZip) ----------

/**
 * Lee un archivo .xlsx y extrae todos los valores de una columna (por letra),
 * detectando automáticamente la hoja real y soportando shared strings + inline strings.
 */
export const leerColumnaXlsx = async (file, colLetra) => {
  const zip = await JSZip.loadAsync(file);

  const sheetPath = await resolverPrimeraHojaPath(zip);
  const sheetFile = zip.file(sheetPath);
  if (!sheetFile) {
    throw new Error(`No se encontró la hoja "${sheetPath}" dentro del archivo .xlsx.`);
  }
  const sheetXml = await sheetFile.async('text');

  // sharedStrings para texto
  const sharedStringsFile = zip.file('xl/sharedStrings.xml');
  let sharedStrings = [];
  if (sharedStringsFile) {
    const sharedXml = await sharedStringsFile.async('text');
    const sharedDoc = new DOMParser().parseFromString(sharedXml, 'application/xml');
    const siNodes = sharedDoc.getElementsByTagName('si');
    sharedStrings = Array.from(siNodes).map((si) => {
      const tNodes = si.getElementsByTagName('t');
      return Array.from(tNodes).map((t) => t.textContent).join('');
    });
  }

  const sheetDoc = new DOMParser().parseFromString(sheetXml, 'application/xml');
  const cellNodes = Array.from(sheetDoc.getElementsByTagName('c'));

  const valores = [];
  cellNodes.forEach((cell) => {
    const ref = cell.getAttribute('r'); // ej. "D23"
    if (!ref) return;
    const letraCol = ref.match(/[A-Z]+/)[0];
    if (letraCol !== colLetra) return;

    valores.push(obtenerValorCelda(cell, sharedStrings));
  });

  return valores;
};

// ---------- Lectura de .csv (con detección automática de separador y de BOM/encoding) ----------

export const leerCsv = (file) => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        let texto = e.target.result;
        // Quita el BOM si viene incluido (típico de exportaciones de Sharepoint/Excel)
        texto = texto.replace(/^\uFEFF/, '');

        const lineas = texto
          .split(/\r?\n/)
          .map((l) => l.trim())
          .filter((l) => l.length > 0);

        if (lineas.length === 0) {
          resolve([]);
          return;
        }

        // Detectar separador automáticamente entre coma (,) o punto y coma (;)
        const primeraLinea = lineas[0];
        const numComas = (primeraLinea.match(/,/g) || []).length;
        const numPuntoComas = (primeraLinea.match(/;/g) || []).length;
        const separador = numPuntoComas > numComas ? ';' : ',';

        const filas = lineas.map((linea) =>
          linea.split(separador).map((c) => c.trim().replace(/^"|"$/g, ''))
        );

        // Descarta encabezado si la primera columna no parece cédula numérica
        if (filas.length > 0) {
          const primeraCelda = normalizarCedula(filas[0][0]);
          if (primeraCelda.length === 0) {
            filas.shift();
          }
        }

        const registros = filas
          .map((cols) => ({
            cedula: normalizarCedula(cols[0]),
            nombre: (cols[1] || '').trim()
          }))
          .filter((r) => r.cedula.length > 0);

        resolve(registros);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = () => reject(new Error('No se pudo leer el archivo CSV'));
    reader.readAsText(file, 'UTF-8');
  });
};

// ---------- Validación principal ----------

/**
 * Compara el historial (.xlsx, columna D = cédulas) contra la lista exportada
 * de Sharepoint (.csv, columna A = cédulas, columna B = nombres).
 * Devuelve estadísticas detalladas, encontrados con nombre y faltantes con nombre.
 */
export const validarEmpleados = async (historialFile, sharepointFile) => {
  if (!historialFile || !sharepointFile) {
    throw new Error('Debes cargar ambos archivos antes de validar.');
  }

  // 1. Leer Historial (Excel, columna D)
  const cedulasHistorialRaw = await leerColumnaXlsx(historialFile, 'D');
  const cedulasHistorial = new Set(
    cedulasHistorialRaw.map(normalizarCedula).filter((c) => c.length > 0)
  );

  if (cedulasHistorial.size === 0) {
    throw new Error('No se encontraron cédulas válidas en la columna D del archivo de historial.');
  }

  // 2. Leer Sharepoint (CSV, columna A = cédula, columna B = nombre)
  const nombreArchivoSp = sharepointFile.name.toLowerCase();
  if (!nombreArchivoSp.endsWith('.csv')) {
    throw new Error('El archivo de Sharepoint debe ser un .csv (exportado desde Sharepoint).');
  }

  const registrosSharepoint = await leerCsv(sharepointFile);

  if (registrosSharepoint.length === 0) {
    throw new Error('No se encontraron registros válidos en el archivo de Sharepoint.');
  }

  // 3. Procesar coincidencias y faltantes
  const encontrados = [];
  const noEncontrados = [];

  registrosSharepoint.forEach((reg) => {
    if (cedulasHistorial.has(reg.cedula)) {
      encontrados.push(reg);
    } else {
      noEncontrados.push(reg);
    }
  });

  const totalSharepoint = registrosSharepoint.length;
  const porcentaje = totalSharepoint > 0 ? (encontrados.length / totalSharepoint) * 100 : 0;
  const estado = noEncontrados.length === 0 ? 'EXITO' : 'INCONSISTENCIAS';

  return {
    encontrados,
    no_encontrados: noEncontrados,
    totalSharepoint,
    totalAlta: cedulasHistorial.size,
    porcentaje: parseFloat(porcentaje.toFixed(2)),
    estado,
    mensajeEstado: noEncontrados.length === 0
      ? 'VALIDACIÓN COMPLETADA EXITOSAMENTE: Todos los empleados de SharePoint están registrados en el historial.'
      : 'VALIDACIÓN CON INCONSISTENCIAS: Se encontraron empleados en SharePoint sin registro en el historial.'
  };
};

// ---------- Construcción manual de un .xlsx (vía JSZip) ----------

const escaparXml = (valor) =>
  String(valor)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');

// Convierte un número de columna (1, 2, 3...) a letra (A, B, C...)
const numeroAColumna = (n) => {
  let letra = '';
  while (n > 0) {
    const resto = (n - 1) % 26;
    letra = String.fromCharCode(65 + resto) + letra;
    n = Math.floor((n - 1) / 26);
  }
  return letra;
};

// Genera el XML de una hoja a partir de una matriz de filas (arrays de valores)
const generarSheetXml = (filas, anchosCol = []) => {
  const colsXml = anchosCol.length
    ? `<cols>${anchosCol
        .map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`)
        .join('')}</cols>`
    : '';

  const filasXml = filas
    .map((fila, filaIdx) => {
      const numFila = filaIdx + 1;
      const celdasXml = fila
        .map((valor, colIdx) => {
          const ref = `${numeroAColumna(colIdx + 1)}${numFila}`;
          if (valor === null || valor === undefined || valor === '') {
            return '';
          }
          if (typeof valor === 'number' && Number.isFinite(valor)) {
            return `<c r="${ref}"><v>${valor}</v></c>`;
          }
          return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escaparXml(valor)}</t></is></c>`;
        })
        .join('');
      return `<row r="${numFila}">${celdasXml}</row>`;
    })
    .join('');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${colsXml}<sheetData>${filasXml}</sheetData></worksheet>`;
};

/**
 * Crea un .xlsx (Blob) con varias hojas, sin depender de librerías externas de Excel.
 * hojas: [{ nombre: 'Resumen', filas: [[...],[...]], anchosCol: [20, 40] }, ...]
 */
const crearWorkbookXlsx = async (hojas) => {
  const zip = new JSZip();

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
${hojas
  .map(
    (_, i) =>
      `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
  )
  .join('\n')}
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
  );

  zip.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets>
${hojas
  .map(
    (h, i) =>
      `<sheet name="${escaparXml(h.nombre)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`
  )
  .join('\n')}
</sheets>
</workbook>`
  );

  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${hojas
  .map(
    (_, i) =>
      `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`
  )
  .join('\n')}
<Relationship Id="rId${hojas.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`
  );

  // Estilos mínimos (obligatorios para que el archivo sea válido)
  zip.file(
    'xl/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="1"><fill><patternFill patternType="none"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`
  );

  hojas.forEach((h, i) => {
    zip.file(`xl/worksheets/sheet${i + 1}.xml`, generarSheetXml(h.filas, h.anchosCol));
  });

  return zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  });
};

// ---------- Exportar resultados a un archivo Excel (.xlsx) descargable ----------

/**
 * Genera un .xlsx con 3 hojas: Resumen, Validados y No Encontrados,
 * construido a mano con JSZip (sin librerías externas de Excel).
 */
export const exportarResultadosExcel = async (resultados) => {
  if (!resultados || !resultados.encontrados) return;

  const hojaResumen = {
    nombre: 'Resumen',
    anchosCol: [26, 60],
    filas: [
      ['Informe de Validación de Empleados'],
      [],
      ['Total en Sharepoint', resultados.totalSharepoint],
      ['Total en Historial', resultados.totalAlta],
      ['Validados', resultados.encontrados.length],
      ['No encontrados', resultados.no_encontrados.length],
      ['Porcentaje de validación', `${resultados.porcentaje}%`],
      ['Estado', resultados.estado],
      ['Mensaje', resultados.mensajeEstado]
    ]
  };

  const hojaValidados = {
    nombre: 'Validados',
    anchosCol: [16, 35, 14],
    filas: [
      ['Cedula', 'Nombre', 'Estado'],
      ...resultados.encontrados.map((e) => [e.cedula, e.nombre, 'VALIDADO'])
    ]
  };

  const hojaNoEncontrados = {
    nombre: 'No Encontrados',
    anchosCol: [16, 35, 16],
    filas: [
      ['Cedula', 'Nombre', 'Estado'],
      ...resultados.no_encontrados.map((e) => [e.cedula, e.nombre, 'NO ENCONTRADO'])
    ]
  };

  const blob = await crearWorkbookXlsx([hojaResumen, hojaValidados, hojaNoEncontrados]);

  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.setAttribute('href', url);
  link.setAttribute('download', 'Informe_Validacion_Empleados.xlsx');
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
};