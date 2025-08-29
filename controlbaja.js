const fs = require('fs');
const path = require('path');
const xlsx = require('xlsx');
const axios = require('axios');
const sql = require('mssql');
const dayjs = require('dayjs');
const customParseFormat = require('dayjs/plugin/customParseFormat');
require('dayjs/locale/es');
dayjs.extend(customParseFormat);
dayjs.locale('es');

// Config SQL Server
//Preguntar a Blas para usar variables de entorno
const sqlConfig = {
  user: 'sa',
  password: 'MultiSolutions2024.',
  server: '170.83.242.254',
  port: 1444,
  database: 'Menmar',
  options: {
    trustServerCertificate: ('true') === 'true'
  }
};

// Configuración
//const FILE_PATH = '/opt/recordatorio/menmar.xlsx';
const FILE_PATH = path.join('C:', 'recordatorio', 'menmar.xlsx');//En windows
const API_BASE = 'https://apiv2.wispcontrol.com/api';
const AUTH_TOKEN = 'REKGFNe36PaJVKmTMkuZqSHiflk5QUNE28AB0iDp';

// Consultar API de datos del usuario
async function obtenerDatosUsuario(id) {
  try {
    const url = `${API_BASE}/data/user/read/id/${id}`;
    const response = await axios.get(url, {
      headers: {
        'Authorization': `Bearer ${AUTH_TOKEN}`,
        'accept': 'application/json',
      }
    });
    return response.data;
  } catch (error) {
    if (error.response && error.response.status === 404) {
      return null;
    }
    console.error(`❌ Error al obtener datos del usuario ID ${id}:`, error.message);
    return null;
  }
}

// Actualizar estados en el Excel
async function actualizarEstadosEnExcel(filePath) {
  const workbook = xlsx.readFile(filePath);
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const range = xlsx.utils.decode_range(sheet['!ref']);
  const totalFilas = range.e.r;

  console.log(`📄 Procesando ${totalFilas} filas del Excel...`);
  const fechaActual = dayjs().format('DD/MM/YYYY');
  sheet['B1'] = { t: 's', v: `Actualizado: ${fechaActual}` };
  console.log(`🕒 Fecha de actualización escrita en B1: ${fechaActual}`);
  for (let row = 1; row <= totalFilas; row++) {
    const celdaID = sheet[`A${row}`];
    if (!celdaID || !celdaID.v) continue;

    const id = parseInt(celdaID.v, 10);
    console.log(`🔍 Consultando ID ${id} (fila ${row})...`);

    const datos = await obtenerDatosUsuario(id);
    let estado = '';

    if (datos && Array.isArray(datos.cliente) && datos.cliente.length > 0) {
      const estadoRaw = datos.cliente[0].gcl_estado;
      if (estadoRaw) {
        if (estadoRaw.toLowerCase() === 'alta') {
          estado = 'A';
        } else if (estadoRaw.toLowerCase() === 'baja') {
          estado = 'B';
        }
      }
    }

    const celdaEstado = `B${row}`;
    sheet[celdaEstado] = { t: 's', v: estado };
    console.log(`✏️ Escribiendo "${estado || '-'}" en B${row}`);
  }

  // Actualizar rango en caso de que no existiera columna B
  sheet['!ref'] = xlsx.utils.encode_range({
    s: range.s,
    e: { c: Math.max(range.e.c, 1), r: range.e.r }
  });

  xlsx.writeFile(workbook, filePath);
  console.log('✅ Actualización completada.');
}

// Ejecutar proceso
actualizarEstadosEnExcel(FILE_PATH);

/////////////////////////////////////////////////////////////////////////////
/////////////////////////////////////////////////////////////////////////////
//+++++++++++++++++++++++update de datos en la BD++++++++++++++++++++++++++ 
// si la api trae vacio y queremos que pise ponemos la conste true
// Si la api trae vacio y no queremos que se pise nuestra BD dejamos en false
const WRITE_EMPTY_FIELDS = false; //dejo por si acaso este control

// =================== Utilitarios ===================
function isEmptyLike(v) {
  return v === undefined || v === null || (typeof v === 'string' && v.trim() === '');
}

// Para no escribir vacio mando null y mantengo el valor actual en UPDTE
function maybeNull(v) {
  if (WRITE_EMPTY_FIELDS) return v ?? null;
  return isEmptyLike(v) ? null : v;
}

//Funcion para limpiar espacio con trim y convertir a String para el sql a ejecutar insert o update
function trimOrNull(v) {
  if (v === undefined || v === null) return null;
  return String(v).trim();
}

// =================== Mapeo API -> BD ===================
/**
 *      CliId: gcl_id,                                           
        CliNom: gcl_nombre                          
        CliRuc: gcl_documento_ident                 
        CliCalle: gcl_direccion                     
        CliTel: fpc_telf1 o fpc_telf2                                
        CliCel: fpc_telf1 o fpc_telf2                                
        CliCorreo: fpc_email               
        CliEst: gcl_estado                          
        Cliubi: ubicacion concat de latitud y longitud
        CliCallEnt: cliCiudad
        CliConNom: personaContacto variable de codigo fpc_nombre
 * 
 */
function mapApiToDb(apiJson) {
  //Controlo que venga el json
  if (!apiJson || !apiJson.cliente || apiJson.cliente.length === 0) return null;

  const c = apiJson.cliente[0]; //inicia desde el primer valor 

  // Control de contacto(defecto o primero)
  const contacto =
    (Array.isArray(c.factpersonacontacto) && c.factpersonacontacto.find(x => x.fpc_defecto)) ||
    (Array.isArray(c.factpersonacontacto) && c.factpersonacontacto[0]) ||
    {};

  // Control de ciudad(genera si existe)
  const ciudad =
    (c.geneciudad && typeof c.geneciudad === 'object')
      ? c.geneciudad
      : {};

  // teléfonos:
  // - Tel: fijo o principal
  // - Cel: móvil si viene, de lo contrario el mismo Tel
  const telApi = contacto?.fpc_telf1 ?? contacto?.fpc_telf2 ?? null;
  const celApi = contacto?.fpc_movil ?? telApi ?? null;
  //Nombre de la ciudad
  const cliCiudad = ciudad?.gci_nombre ?? null;
  //Concatenacion de ubicacion longitud y latitud
  const lat = ciudad?.latitud ?? null;
  const lon = ciudad?.longitud ?? null;
  const ubicacion = (lat !== null && lon !== null) ? `${lat},${lon}` : null;
  //Nombre del contacto
  const personaContacto = contacto?.fpc_nombre ?? null

  return {
    CliId: c.gcl_id,
    CliNom: trimOrNull(c.gcl_nombre),
    CliRuc: trimOrNull(c.gcl_documento_ident),
    CliCalle: trimOrNull(c.gcl_direccion),
    CliTel: trimOrNull(telApi),
    CliCel: trimOrNull(celApi),
    CliCorreo: trimOrNull(contacto?.fpc_email),
    CliEst: trimOrNull(c.gcl_estado),
    Cliubi: trimOrNull(ubicacion),
    CliCallEnt: trimOrNull(cliCiudad),
    CliConNom: trimOrNull(personaContacto)
  };
}

// =================== SQL: UPDATE / INSERT ===================
async function upsertCliente(pool, data) {
  const req = pool.request();
  req.input('CliId', Number.isInteger(data.CliId) ? sql.Int : sql.NVarChar(20), data.CliId);
  req.input('CliNom', sql.NVarChar(200), maybeNull(data.CliNom));
  req.input('CliRuc', sql.NVarChar(30), maybeNull(data.CliRuc));
  req.input('CliCalle', sql.NVarChar(255), maybeNull(data.CliCalle));
  req.input('CliTel', sql.NVarChar(50), maybeNull(data.CliTel));
  req.input('CliCel', sql.NVarChar(50), maybeNull(data.CliCel));
  req.input('CliCorreo', sql.NVarChar(120), maybeNull(data.CliCorreo));
  req.input('CliEst', sql.NVarChar(20), maybeNull(data.CliEst));
  req.input('Cliubi', sql.NVarChar(50), maybeNull(data.Cliubi));
  req.input('CliCallEnt', sql.NVarChar(100), maybeNull(data.CliCallEnt) ?? null);
  req.input('CliConNom', sql.NVarChar(200), maybeNull(data.CliConNom) ?? null);
  // 1) UPDATE directo
  const updateSql = `
    UPDATE Menmar.dbo.Cliente
    SET
      CliNom    = COALESCE(@CliNom,    CliNom),
      CliRuc    = COALESCE(@CliRuc,    CliRuc),
      CliCalle  = COALESCE(@CliCalle,  CliCalle),
      CliTel    = COALESCE(@CliTel,    CliTel),
      CliCel    = COALESCE(@CliCel,    CliCel),
      CliCorreo = COALESCE(@CliCorreo, CliCorreo),
      CliEst     = COALESCE(@CliEst,    CliEst),
      Cliubi     = COALESCE(@Cliubi,     Cliubi),  
      CliCallEnt = COALESCE(@CliCallEnt, CliCallEnt),
      CliConNom  = COALESCE(@CliConNom,  CliConNom)
    WHERE CliId = @CliId;
  `;

  const upd = await req.query(updateSql);
  const rows = upd?.rowsAffected?.[0] || 0;

  if (rows > 0) return { action: 'actualizado' };

  // 2) Si no existe, insert
  /*const req2 = pool.request();
  req2.input('CliId', Number.isInteger(data.CliId) ? sql.Int : sql.NVarChar(20), data.CliId);
  req2.input('CliNom', sql.NVarChar(200), data.CliNom ?? null);
  req2.input('CliRuc', sql.NVarChar(30), data.CliRuc ?? null);
  req2.input('CliCalle', sql.NVarChar(255), data.CliCalle ?? null);
  req2.input('CliTel', sql.NVarChar(50), data.CliTel ?? null);
  req2.input('CliCel', sql.NVarChar(50), data.CliCel ?? null);
  req2.input('CliCorreo', sql.NVarChar(120), data.CliCorreo ?? null);
  req2.input('CliEst', sql.NVarChar(20), data.CliEst ?? null);
  req2.input('Cliubi', sql.NVarChar(50), maybeNull(data.Cliubi));
  req2.input('CliCallEnt', sql.NVarChar(100), maybeNull(data.CliCallEnt));
  req2.input('CliConNom', sql.NVarChar(200), maybeNull(data.CliConNom));

  const insertSql = `
      INSERT INTO Menmar.dbo.Cliente
      (CliId, CliNom, CliRuc, CliCalle, CliTel, CliCel, CliCorreo, CliEst, Cliubi, CliCallEnt, CliConNom)
      VALUES
      (@CliId, @CliNom, @CliRuc, @CliCalle, @CliTel, @CliCel, @CliCorreo, @CliEst, @Cliubi,@CliCallEnt, @CliConNom);
  `;

  await req2.query(insertSql);
  return { action: 'insertado' };*/
}

// =================== EJECUCION POR INDICADORES ===================
async function sincClientePorId(cliId) {
  // 1) Traer API
  const api = await obtenerDatosUsuario(cliId);
  if (!api) {
    console.log(`No se encontraron datos en la API para ID ${cliId}.`);
    return;
  }

  // 2) Mapear
  const data = mapApiToDb(api);
  if (!data) {
    console.log(`La API no retornó "cliente" para ID ${cliId}.`);
    return;
  }

  // 3) Conectar y upsert
  let pool;
  try {
    pool = await sql.connect(sqlConfig);
    const { action } = await upsertCliente(pool, data);
    console.log(`Cliente ${cliId} ${action}.`);
  } catch (err) {
    console.error('Error al sincronizar:', err);
  } finally {
    if (pool) await pool.close();
  }
}

// =================== EXCEL: leer IDs y sincronizar con UNA sola conexión ===================
//
function leerIdsDesdeExcel(filePath) {
  const workbook = xlsx.readFile(filePath);
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const rows = xlsx.utils.sheet_to_json(sheet, { header: 1, defval: null });

  const ids = [];
  for (let i = 0; i < rows.length; i++) {
    const raw = rows[i]?.[0]; // Columna A
    const n = parseInt(raw, 10);
    if (!Number.isNaN(n)) ids.push(n);
  }
  return [...new Set(ids)]; // sin duplicados
}

// =================== EXCEL: leer IDs y sincronizar con UNA sola conexión ===================
function leerIdsDesdeExcel(filePath) {
  const workbook = xlsx.readFile(filePath);
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const rows = xlsx.utils.sheet_to_json(sheet, { header: 1, defval: null });

  const ids = [];
  for (let i = 0; i < rows.length; i++) {
    const raw = rows[i]?.[0]; // Columna A
    const n = parseInt(raw, 10);
    if (!Number.isNaN(n)) ids.push(n);
  }
  return [...new Set(ids)]; // sin duplicados
}

async function sincronizarIdsDesdeExcel(filePath) {
  if (!fs.existsSync(filePath)) {
    console.error(`No existe el archivo Excel en: ${filePath}`);
    return;
  }

  const ids = leerIdsDesdeExcel(filePath);
  if (ids.length === 0) {
    console.log('No se encontraron IDS válidos en la primera columna del excel.');
    return;
  }
  console.log(`🔢 IDS a sincronizar: ${ids.length}`);

  let pool;
  try {
    pool = await sql.connect(sqlConfig);

    for (const id of ids) {
      try {
        const api = await obtenerDatosUsuario(id);
        if (!api) {
          console.log(`(ID ${id}) sin datos en API`);
          continue;
        }

        const data = mapApiToDb(api);
        if (!data) {
          console.log(`(ID ${id}) API sin "cliente"`);
          continue;
        }

        const { action } = await upsertCliente(pool, data);
        console.log(`(ID ${id}) ${action}`);
      } catch (e) {
        console.error(`(ID ${id}) error upsert:`, e.message);
      }
    }
    console.log('Sincronización por Excel finalizada.');
  } catch (e) {
    console.error('Error general:', e.message);
  } finally {
    if (pool) await pool.close();
  }
}

// Ejecutar sincronizar
// =================== Punto de entrada ===================
// if 
// - node syncCliente.js <CliId>  -> modo individual (compatibilidad)
// else
// - node syncCliente.js          -> modo Excel (lee IDs de col A)
// endif
(async () => {
  const argId = process.argv[2];
  if (argId) {
    console.log(`Modo individual (ID=${argId})`);
    await sincClientePorId(parseInt(argId, 10));
  } else {
    console.log('Modo Excel (sin argumentos)');
    await sincronizarIdsDesdeExcel(FILE_PATH);
  }
})();
//----------------------update de datos en la BD------------------------------------



