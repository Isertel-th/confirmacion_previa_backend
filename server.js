const express = require('express');
const cors = require('cors');
const xlsx = require('xlsx');
const multer = require('multer');
const path = require('path');
const stream = require('stream');
const { google } = require('googleapis');

const app = express();
const PORT = process.env.PORT || 3001;

// -------------------------------------------------------------
// CONFIGURACIÓN CORS
// -------------------------------------------------------------
const corsOptions = {
  origin: [
    'https://confirmacion-previa-frontend.vercel.app'
  ],
  methods: ['GET', 'POST', 'PUT', 'DELETE', 'OPTIONS'],
  allowedHeaders: ['Content-Type', 'Authorization'],
  optionsSuccessStatus: 204
};

app.use(cors(corsOptions));
app.options(/.*/, cors(corsOptions));

app.use(express.json());

// -------------------------------------------------------------
// CONFIGURACIÓN DE GOOGLE DRIVE (RENDER / LOCAL)
// -------------------------------------------------------------
const authConfig = process.env.GOOGLE_CREDENTIALS
  ? { credentials: JSON.parse(process.env.GOOGLE_CREDENTIALS), scopes: ['https://www.googleapis.com/auth/drive'] }
  : { keyFile: path.join(__dirname, 'credentials.json'), scopes: ['https://www.googleapis.com/auth/drive'] };

const auth = new google.auth.GoogleAuth(authConfig);
const drive = google.drive({ version: 'v3', auth });

// ID Real de tu archivo Excel en Google Drive
const FILE_ID_BASE = '1Y2p2S6NXHIfAutb_PsqJAFvvyqHSGz62';

// Archivos locales para usuarios y observaciones
const PATH_USERS = path.join(__dirname, 'docs', 'usuarios.xlsx');
const PATH_OBS = path.join(__dirname, 'docs', 'observaciones.xlsx');

// ✅ NUEVA FUNCIÓN: Normalizar cualquier formato de fecha a DD/MM/AAAA
function normalizarFecha(fecha) {
  if (!fecha) return '';
  let texto = String(fecha).trim();
  
  // Caso 1: Ya viene como DD/MM/AAAA
  if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(texto)) {
    return texto;
  }
  
  // Caso 2: Viene como MM/DD/AA → convertir a DD/MM/AAAA
  const mmddaa = /^(\d{1,2})\/(\d{1,2})\/(\d{2})$/;
  let m = texto.match(mmddaa);
  if (m) {
    let mes = m[1], dia = m[2], anio = '20' + m[3];
    return `${dia}/${mes}/${anio}`;
  }
  
  // Caso 3: Viene como AAAA/MM/DD → convertir a DD/MM/AAAA
  const aaaammdd = /^(\d{4})\/(\d{1,2})\/(\d{1,2})$/;
  m = texto.match(aaaammdd);
  if (m) {
    let anio = m[1], mes = m[2], dia = m[3];
    return `${dia}/${mes}/${anio}`;
  }
  
  // Si llega como objeto Date
  if (fecha instanceof Date) {
    const d = String(fecha.getDate()).padStart(2, '0');
    const M = String(fecha.getMonth() + 1).padStart(2, '0');
    const y = fecha.getFullYear();
    return `${d}/${M}/${y}`;
  }
  
  return texto;
}


function leerExcelLocal(ruta) {
  const fs = require('fs');
  if (!fs.existsSync(ruta)) return [];
  try {
    const libro = xlsx.readFile(ruta, { cellDates: false }); // ❌ NO convertir fechas automáticamente
    const hoja = libro.Sheets[libro.SheetNames[0]];
    return xlsx.utils.sheet_to_json(hoja, { 
      raw: false, 
      defval: '',
      dateNF: 'DD/MM/YYYY' // ✅ Leer fechas ya formateadas como texto
    });
  } catch (err) {
    console.error('Error al leer Excel local:', err);
    return [];
  }
}

async function leerExcelDrive(fileId) {
  try {
    const res = await drive.files.get(
      { fileId: fileId, alt: 'media' },
      { responseType: 'arraybuffer' }
    );
    const libro = xlsx.read(res.data, { cellDates: false }); // ❌ NO convertir a Date
    const hoja = libro.Sheets[libro.SheetNames[0]];
    return xlsx.utils.sheet_to_json(hoja, { 
      raw: false, 
      defval: '',
      dateNF: 'DD/MM/YYYY' // ✅ Mantener formato DD/MM/AAAA
    });
  } catch (err) {
    console.error('Error al leer Excel desde Drive:', err.message);
    return [];
  }
}

// Función para GUARDAR / ACTUALIZAR Excel en Google Drive
async function guardarExcelDrive(fileId, datos) {
  try {
    const hoja = xlsx.utils.json_to_sheet(datos);
    const libro = xlsx.utils.book_new();
    xlsx.utils.book_append_sheet(libro, hoja, 'Hoja1');
    const buffer = xlsx.write(libro, { type: 'buffer', bookType: 'xlsx' });

    const bufferStream = new stream.PassThrough();
    bufferStream.end(buffer);

    await drive.files.update({
      fileId: fileId,
      media: {
        mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        body: bufferStream,
      },
    });
    console.log('✅ Archivo actualizado correctamente en Google Drive');
  } catch (err) {
    console.error('Error al guardar Excel en Drive:', err.message);
  }
}

// -------------------------------------------------------------
// ENDPOINTS Y RUTAS DE LA API
// -------------------------------------------------------------

// Login de usuarios
app.post('/api/login', (req, res) => {
  const { usuario, clave } = req.body;
  const usuarios = leerExcelLocal(PATH_USERS);
  const encontrado = usuarios.find(u => 
    String(u.USERNAME).trim() === String(usuario).trim() && 
    String(u.CONTRASEÑA).trim() === String(clave).trim()
  );
  if (encontrado) {
    res.json({ ok: true, perfil: encontrado.ROL, nombre: encontrado.USERNAME });
  } else {
    res.status(401).json({ ok: false, mensaje: 'Credenciales incorrectas' });
  }
});

// Listas de observaciones
app.get('/api/listas', (req, res) => {
  let observaciones = leerExcelLocal(PATH_OBS).map(o => o.OBSERVACION).filter(Boolean);
  observaciones = observaciones.filter(obs => obs.toLowerCase() !== 'pendiente');
  res.json({ observaciones });
});

// Obtener datos desde Google Drive
// Obtener datos desde Google Drive
app.get('/api/datos', async (req, res) => {
  try {
    let datos = await leerExcelDrive(FILE_ID_BASE);

    if (!datos || datos.length === 0) return res.json([]);
    
datos = datos.map(d => {
  let fechaProg = d['FECHA DE PROGRAMACIÓN'] || d['FECHA DE PROGRAMACION'] || d['FECHA PROG.'] || '';
  return { 
    ...d, 
    'FECHA DE PROGRAMACIÓN': normalizarFecha(fechaProg) // ✅ Normalizar siempre
  };
});

    res.json(datos);
  } catch (error) {
    console.error('Error en /api/datos:', error);
    res.status(500).json([]);
  }
});

// Editar registros en Google Drive (Actualiza TODAS las filas que compartan el mismo ID de TAREA)
app.put('/api/editar', async (req, res) => {
  try {
    const items = Array.isArray(req.body) ? req.body : [req.body];
    let datos = await leerExcelDrive(FILE_ID_BASE);
    let editados = 0;

    items.forEach(item => {
      const { tarea, operador, observacion, fechaRegistro } = item;
      if (!observacion || observacion.toLowerCase() === 'pendiente') return;

      const tareaBuscada = String(tarea).trim();

      // Recorremos toda la base para actualizar CUALQUIER fila que tenga este mismo número de TAREA
      datos.forEach(d => {
        if (String(d.TAREA).trim() === tareaBuscada) {
          d.Operador = operador;
          d.Observacion = observacion;
          d['Fecha de Registro'] = fechaRegistro;
          d.NuevoRegistro = false;
          editados++;
        }
      });
    });

    await guardarExcelDrive(FILE_ID_BASE, datos);
    res.json({ ok: true, mensaje: `Se sincronizaron y guardaron los cambios para ${editados} registros asociados en Google Drive.` });
  } catch (error) {
    res.status(500).json({ mensaje: 'Error al actualizar: ' + error.message });
  }
});

// Descargar Excel Completo desde Google Drive
app.get('/api/descargar', async (req, res) => {
  try {
    let datos = await leerExcelDrive(FILE_ID_BASE);
    if (!datos || datos.length === 0) {
      return res.status(404).json({ mensaje: 'Aún no existe una base de datos para descargar.' });
    }

    const datosExportar = datos.map(d => ({
      TAREA: d.TAREA || '',
      ORDEN: d.ORDEN || '',
      CIUDAD: d.CIUDAD || '',
      TECNICO: d.TECNICO || d['TÉCNICO'] || '',
      CONTRATO: d.CONTRATO || '',
      CLIENTE: d.CLIENTE || '',
      'FECHA DE PROGRAMACIÓN': d['FECHA DE PROGRAMACIÓN'] || d['FECHA DE PROGRAMACION'] || '',
      Operador: d.Operador || '',
      'Fecha de Registro': d['Fecha de Registro'] || '',
      Observacion: d.Observacion || 'Pendiente'
    }));

    const hoja = xlsx.utils.json_to_sheet(datosExportar);
    const libro = xlsx.utils.book_new();
    xlsx.utils.book_append_sheet(libro, hoja, 'Base_Gestion');

    const buffer = xlsx.write(libro, { type: 'buffer', bookType: 'xlsx' });
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename=Base_Gestion_Completa.xlsx');
    res.send(buffer);
  } catch (error) {
    res.status(500).json({ mensaje: 'Error al generar la descarga: ' + error.message });
  }
});


// Cargar / Integrar nuevos Excel en la base de Google Drive
const carga = multer({ storage: multer.memoryStorage() });
app.post('/api/cargar-excel', carga.single('archivo'), async (req, res) => {
  const { tipo } = req.body;
  if (tipo !== 'base') {
    return res.status(400).json({ mensaje: 'Tipo de archivo no válido' });
  }

  try {
// ✅ DESPUÉS:
    const libro = xlsx.read(req.file.buffer, { cellDates: false });
    const hoja = libro.Sheets[libro.SheetNames[0]];
    const datosNuevos = xlsx.utils.sheet_to_json(hoja, { 
      raw: false, 
      defval: '',
      dateNF: 'DD/MM/YYYY'
    });

    let baseActual = await leerExcelDrive(FILE_ID_BASE);
    baseActual = baseActual.map(d => ({ ...d, NuevoRegistro: false }));

    let nuevosPendientes = 0;
    let recuperadosGestionados = 0;

datosNuevos.forEach(nuevo => {
  const norm = {};
  Object.keys(nuevo).forEach(k => norm[k.trim().toUpperCase()] = nuevo[k]);

  const tarea = norm['TAREA'] || nuevo['TAREA'] || nuevo['Tarea'];
  if (!tarea) return;

  const obsSubida = (nuevo['Observacion'] || nuevo['OBSERVACION'] || norm['OBSERVACION'] || '').toString().trim();
  const opSubido = (nuevo['Operador'] || nuevo['OPERADOR'] || norm['OPERADOR'] || '').toString().trim();
  const fechaRegSubida = (nuevo['Fecha de Registro'] || nuevo['FECHA DE REGISTRO'] || norm['FECHA DE REGISTRO'] || '').toString().trim();
  
  // ✅ Normalizar fecha de programación
  let fechaProg = norm['FECHA DE PROGRAMACIÓN'] || norm['FECHA DE PROGRAMACION'] || norm['FECHA PROG.'] || '';
  fechaProg = normalizarFecha(fechaProg);

  const existe = baseActual.find(b => String(b.TAREA).trim() === String(tarea).trim());

  if (!existe) {
    const estaGestionado = obsSubida !== '' && obsSubida.toLowerCase() !== 'pendiente';

    baseActual.push({
      TAREA: tarea,
      ORDEN: norm['ORDEN'] || '',
      CIUDAD: norm['CIUDAD'] || '',
      TECNICO: norm['TECNICO'] || norm['TÉCNICO'] || '',
      CONTRATO: norm['CONTRATO'] || '',
      CLIENTE: norm['CLIENTE'] || '',
      'FECHA DE PROGRAMACIÓN': fechaProg, // ✅ Ya normalizada
      Operador: opSubido,
      Observacion: obsSubida || 'Pendiente',
      'Fecha de Registro': fechaRegSubida,
      NuevoRegistro: !estaGestionado
    });

    if (estaGestionado) recuperadosGestionados++;
    else nuevosPendientes++;
  }
});
    await guardarExcelDrive(FILE_ID_BASE, baseActual);
    res.json({ 
      ok: true, 
      mensaje: `Archivo procesado en Drive. Nuevos pendientes: ${nuevosPendientes}. Gestionados cargados/recuperados: ${recuperadosGestionados}.` 
    });
  } catch (error) {
    res.status(500).json({ mensaje: 'Error al procesar el archivo: ' + error.message });
  }
});

app.listen(PORT, () => console.log(`Servidor en puerto ${PORT}`));