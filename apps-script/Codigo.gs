/**
 * C-Finanzas — Backend Google Apps Script (v4 Apple Edition + Gemini OCR)
 * Hoja: Finanzas_Personales
 * Pestañas: Ingresos, Gastos_Diarios, Pagos_Fijos, Deudas, Control_Gasolina,
 *           Tickets_Super, Detalle_Despensa, Lista_Super
 */

const SPREADSHEET_ID = '1UXqh22QjnOilCbG0AWa7Utfd6mJAgfX0Qn8MapW2N5k';
const DRIVE_FOLDER_NAME = 'Tickets_Finanzas_Personales';
const GEMINI_MODEL = 'gemini-3.5-flash-lite';
const GEMINI_FALLBACK_MODELS = ['gemini-3.5-flash-lite', 'gemini-3.6-flash', 'gemini-3.8-flash'];
const DEFAULT_LISTA_SUPER = 'Súper Principal';

const CATEGORIAS_SUPER = [
  'Despensa / Abarrotes',
  'Lácteos y Huevo',
  'Frutas y Verduras',
  'Carnes y Salchichonería',
  'Alimentos / Congelados',
  'Panadería',
  'Bebidas',
  'Botanas / Antojos',
  'Limpieza / Hogar',
  'Higiene Personal',
  'Mascota',
  'Hogar / Otros'
];

const VEHICULOS_DEFAULT = [
  'Nissan Versa V-Drive 2017',
  'Moto Ayuntamiento'
];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('C-Finanzas')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ==================== UTILIDADES ==================== */

function getSS_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function getTZ_() {
  return Session.getScriptTimeZone() || 'America/Mexico_City';
}

function parseNumero_(val) {
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  if (val === null || val === undefined || val === '') return 0;
  let s = String(val).replace(/[^\d.,-]/g, '').trim();
  if (!s) return 0;
  // Quitar comas o puntos finales colgantes (ej. "1,")
  s = s.replace(/[.,]+$/, '');
  if (!s) return 0;
  const tieneComa = s.includes(',');
  const tienePunto = s.includes('.');
  if (tieneComa && tienePunto) {
    if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
      s = s.replace(/\./g, '').replace(',', '.');
    } else {
      s = s.replace(/,/g, '');
    }
  } else if (tieneComa) {
    const partes = s.split(',');
    s = (partes.length === 2 && partes[1].length <= 2) ? s.replace(',', '.') : s.replace(/,/g, '');
  }
  const num = parseFloat(s);
  return isNaN(num) ? 0 : num;
}

function round2_(n) {
  return Math.round((Number(n) || 0) * 100) / 100;
}

function formatFecha_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, getTZ_(), 'yyyy-MM-dd');
  }
  const str = String(val).trim();
  const isoMatch = str.match(/^(\d{4}-\d{2}-\d{2})/);
  if (isoMatch) return isoMatch[1];
  const dmyMatch = str.match(/^(\d{2})\/(\d{2})\/(\d{4})/);
  if (dmyMatch) return `${dmyMatch[3]}-${dmyMatch[2]}-${dmyMatch[1]}`;
  return str.slice(0, 10);
}

function getMesActualKey_() {
  return Utilities.formatDate(new Date(), getTZ_(), 'yyyy-MM');
}

function generarId_(prefijo) {
  const ts = Utilities.formatDate(new Date(), getTZ_(), 'yyyyMMddHHmmss');
  const rnd = Math.floor(Math.random() * 900 + 100);
  return `${prefijo}-${ts}-${rnd}`;
}

function normalizarTexto_(str) {
  return String(str || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function normalizarCategoriaSuper_(cat) {
  const raw = String(cat || '').trim();
  if (!raw) return 'Hogar / Otros';
  const n = normalizarTexto_(raw);
  if (CATEGORIAS_SUPER.indexOf(raw) !== -1) return raw;
  if (n.includes('despensa') || n.includes('cocina') || n.includes('abarrote')) return 'Despensa / Abarrotes';
  if (n.includes('lacteo') || n.includes('huevo')) return 'Lácteos y Huevo';
  if (n.includes('fruta') || n.includes('verdura') || n.includes('fresco')) return 'Frutas y Verduras';
  if (n.includes('carne') || n.includes('salchich') || n.includes('pollo')) return 'Carnes y Salchichonería';
  if (n.includes('congelad')) return 'Alimentos / Congelados';
  if (n.includes('panader') || n.includes('pan ')) return 'Panadería';
  if (n.includes('bebida') || n.includes('refresco') || n.includes('agua')) return 'Bebidas';
  if (n.includes('botana') || n.includes('antojo') || n.includes('dulce')) return 'Botanas / Antojos';
  if (n.includes('limpieza')) return 'Limpieza / Hogar';
  if (n.includes('bano') || n.includes('personal') || n.includes('higiene')) return 'Higiene Personal';
  if (n.includes('mascota')) return 'Mascota';
  return 'Hogar / Otros';
}

function normalizarTienda_(tienda) {
  const raw = String(tienda || '').trim();
  if (!raw) return 'Sin tienda';
  const n = normalizarTexto_(raw);
  if (n.includes('tres b') || n === '3b' || n.includes('tiendas 3b') || n.includes('tiendas tres b')) return 'Tiendas 3B';
  if (n.includes('soriana')) return 'Soriana';
  if (n.includes('walmart')) return 'Walmart';
  if (n.includes('aurrera')) return 'Bodega Aurrera';
  if (n.includes('chedraui')) return 'Chedraui';
  if (n.includes('costco')) return 'Costco';
  if (n.includes('sams') || n.includes('sam s')) return "Sam's Club";
  if (n.includes('oxxo')) return 'OXXO';
  if (n.includes('farmacia guadalajara') || n.includes('farmacias guadalajara')) return 'Farmacias Guadalajara';
  if (n.includes('similares')) return 'Farmacias Similares';
  return raw;
}

function getOrCreateFolder_(nombre) {
  const folders = DriveApp.getFoldersByName(nombre);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(nombre);
}

function subirArchivoADrive_(base64Data, nombreArchivo, mimeType) {
  if (!base64Data) return '';
  const folder = getOrCreateFolder_(DRIVE_FOLDER_NAME);
  const cleanBase64 = base64Data.includes(',') ? base64Data.split(',')[1] : base64Data;
  const decoded = Utilities.base64Decode(cleanBase64);
  const blob = Utilities.newBlob(decoded, mimeType || 'image/jpeg', nombreArchivo || ('archivo_' + Date.now()));
  const file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {}
  return file.getUrl();
}

function encontrarSiguienteFilaVaciaColA_(sheet, filaInicio) {
  const lastRow = Math.max(sheet.getLastRow(), filaInicio);
  const values = sheet.getRange(filaInicio, 1, lastRow - filaInicio + 1, 1).getValues();
  for (let i = 0; i < values.length; i++) {
    if (!values[i][0] || String(values[i][0]).trim() === '') return filaInicio + i;
  }
  return lastRow + 1;
}

function asegurarColumnaHeader_(sheet, colIndex, titulo) {
  if (!sheet) return;
  const val = String(sheet.getRange(1, colIndex).getValue() || '').trim();
  if (!val) {
    sheet.getRange(1, colIndex).setValue(titulo);
  }
}

function getListasCustom_() {
  const raw = PropertiesService.getScriptProperties().getProperty('LISTAS_SUPER_CUSTOM');
  if (!raw) return [DEFAULT_LISTA_SUPER];
  try {
    const arr = JSON.parse(raw);
    if (!Array.isArray(arr) || !arr.length) return [DEFAULT_LISTA_SUPER];
    const set = new Set([DEFAULT_LISTA_SUPER, ...arr.map(x => String(x || '').trim()).filter(Boolean)]);
    return Array.from(set);
  } catch (e) {
    return [DEFAULT_LISTA_SUPER];
  }
}

function saveListasCustom_(listas) {
  const set = new Set([DEFAULT_LISTA_SUPER, ...(listas || []).map(x => String(x || '').trim()).filter(Boolean)]);
  PropertiesService.getScriptProperties().setProperty('LISTAS_SUPER_CUSTOM', JSON.stringify(Array.from(set)));
}

function obtenerCatalogoProductosExistentes_(ss) {
  const shDet = ss.getSheetByName('Detalle_Despensa');
  if (!shDet || shDet.getLastRow() <= 1) return [];
  const counts = {};
  shDet.getRange(2, 6, shDet.getLastRow() - 1, 1).getValues().forEach(r => {
    const nom = String(r[0] || '').trim();
    if (!nom) return;
    counts[nom] = (counts[nom] || 0) + 1;
  });
  return Object.entries(counts)
    .sort((a, b) => b[1] - a[1])
    .slice(0, 80)
    .map(e => e[0]);
}

/* ==================== GEMINI API (OCR TICKETS, RECIBOS Y GASOLINA) ==================== */

function parseJsonLimpio_(text) {
  let clean = String(text || '').trim();
  if (clean.startsWith('```')) {
    clean = clean.replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/, '').trim();
  }
  try {
    return JSON.parse(clean);
  } catch (e) {
    const start = clean.indexOf('{');
    const end = clean.lastIndexOf('}');
    if (start !== -1 && end > start) {
      return JSON.parse(clean.slice(start, end + 1));
    }
    throw new Error('La respuesta de Gemini no es JSON válido.');
  }
}

function llamarGeminiMultimodal_(prompt, base64Data, mimeType) {
  const props = PropertiesService.getScriptProperties();
  const rawKey = props.getProperty('GEMINI_API_KEY')
    || props.getProperty('gemini_api_key')
    || props.getProperty('Gemini_Api_Key')
    || '';
  const apiKey = String(rawKey).trim();
  if (!apiKey) {
    throw new Error('Falta GEMINI_API_KEY en Propiedades del script (Configuración del proyecto > Propiedades de secuencia de comandos).');
  }
  const cleanBase64 = base64Data.includes(',') ? base64Data.split(',')[1] : base64Data;
  const payload = {
    contents: [{
      parts: [
        { text: prompt },
        { inline_data: { mime_type: mimeType || 'image/jpeg', data: cleanBase64 } }
      ]
    }],
    generationConfig: {
      response_mime_type: 'application/json',
      temperature: 0.1
    }
  };
  const payloadStr = JSON.stringify(payload);
  const modelos = Array.from(new Set([GEMINI_MODEL, ...(GEMINI_FALLBACK_MODELS || [])]));
  let ultimoError = '';

  for (let i = 0; i < modelos.length; i++) {
    const modelo = modelos[i];
    const url = `https://generativelanguage.googleapis.com/v1beta/models/${modelo}:generateContent`;
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'x-goog-api-key': apiKey },
      payload: payloadStr,
      muteHttpExceptions: true
    });

    const code = res.getResponseCode();
    const body = res.getContentText();
    if (code === 200) {
      const parsed = JSON.parse(body);
      const parts = parsed.candidates && parsed.candidates[0] && parsed.candidates[0].content && parsed.candidates[0].content.parts;
      const text = parts && parts.map(p => p.text || '').join('').trim();
      if (!text) throw new Error('Gemini no pudo leer el texto de la imagen. Intenta con mejor luz y enfoque.');
      return parseJsonLimpio_(text);
    }

    ultimoError = `Error Gemini (${code} - ${modelo}): ${body.slice(0, 220)}`;
    // Si es 404 (modelo retirado), 429 (cuota) o 503 (saturado), intentar el siguiente modelo
    if (code !== 404 && code !== 429 && code !== 503) {
      throw new Error(ultimoError);
    }
  }

  throw new Error(ultimoError || 'No se pudo conectar con Gemini.');
}

function analizarTicketConGemini(base64Data, mimeType) {
  const ss = getSS_();
  const catalogo = obtenerCatalogoProductosExistentes_(ss);
  const catalogoHint = catalogo.length
    ? `\nCatálogo de nombres estándar ya usados por el usuario (reutiliza exactamente el mismo nombre si el producto coincide):\n- ${catalogo.join('\n- ')}\n`
    : '';

  const prompt = `Eres un experto leyendo tickets de compra en México (Soriana, Walmart, Bodega Aurrera, Chedraui, Tiendas 3B, OXXO, Costco, Sam's, HEB, farmacias, restaurantes y abarrotes).
Analiza esta imagen y devuelve JSON estricto con esta estructura:
{
  "tienda": "Nombre comercial limpio (ej. Tiendas 3B, Soriana, Walmart, Bodega Aurrera, Chedraui, OXXO)",
  "fecha": "YYYY-MM-DD (si no se distingue el año usa el año actual)",
  "total": 0.00,
  "metodo_pago": "Efectivo | Débito | Crédito | Transferencia",
  "categoria_general": "una de: Súper, Comida fuera, Transporte/Gasolina, Servicios, Casa, Personal, Salud, Otros",
  "es_despensa": true,
  "advertencias": ["lista breve de dudas si alguna línea se ve borrosa o cortada"],
  "productos": [
    {
      "nombre_ticket": "texto exacto como viene impreso en el ticket",
      "nombre_estandar": "nombre limpio, legible y estandarizado en español con marca y presentación si aplica (ej. 'VBDes1L' -> 'Leche Vaca Blanca Deslactosada 1L', 'Hue12pzCR' -> 'Huevo 12 pzas', 'AzucZulka9' -> 'Azúcar Zulka 900g')",
      "categoria": "una de: ${CATEGORIAS_SUPER.join(', ')}",
      "cantidad": 1,
      "unidad": "pza|kg|g|L|ml|paq|bolsa|caja",
      "precio_unitario": 0.00,
      "importe": 0.00
    }
  ]
}
Reglas críticas:
1. Decodifica abreviaturas de tickets mexicanos (como Tiendas 3B o Soriana) en "nombre_estandar" para poder comparar precios entre tiendas.
2. Si un artículo aparece cancelado o con cantidad negativa (ej. -1 o CANCELACION), réstalo del artículo correspondiente o elimínalo; NO devuelvas cantidades ni importes negativos.
3. Si un artículo tiene descuento/ahorro en la línea siguiente, aplica el descuento al importe y precio_unitario de ese artículo.
4. Si un mismo producto aparece en varias líneas iguales, puedes agrupar su cantidad o dejarlo claro, pero asegúrate de que la suma de "importe" coincida con "total" (o explica la diferencia en "advertencias").
5. Usa punto decimal para todos los números. Nunca devuelvas NaN ni cadenas en campos numéricos.${catalogoHint}`;

  const raw = llamarGeminiMultimodal_(prompt, base64Data, mimeType);
  const productosRaw = Array.isArray(raw.productos) ? raw.productos : [];
  const productos = [];

  productosRaw.forEach(p => {
    const nomTicket = String(p.nombre_ticket || p.nombre_estandar || '').trim();
    const nomStd = String(p.nombre_estandar || nomTicket).trim();
    if (!nomStd) return;
    const cantidad = parseNumero_(p.cantidad);
    if (cantidad <= 0) return;
    let pUnit = parseNumero_(p.precio_unitario);
    let importe = parseNumero_(p.importe);
    if (importe <= 0 && pUnit > 0) importe = round2_(cantidad * pUnit);
    if (pUnit <= 0 && importe > 0) pUnit = round2_(importe / cantidad);
    if (importe <= 0) return;
    productos.push({
      nombre_ticket: nomTicket || nomStd,
      nombre_estandar: nomStd,
      categoria: normalizarCategoriaSuper_(p.categoria),
      cantidad: round2_(cantidad),
      unidad: String(p.unidad || 'pza').trim() || 'pza',
      precio_unitario: round2_(pUnit),
      importe: round2_(importe)
    });
  });

  const sumaProductos = round2_(productos.reduce((acc, p) => acc + p.importe, 0));
  const totalLeido = round2_(parseNumero_(raw.total));
  const totalFinal = totalLeido > 0 ? totalLeido : sumaProductos;
  const advertencias = Array.isArray(raw.advertencias) ? raw.advertencias.filter(Boolean).map(String) : [];

  if (productos.length > 0 && totalFinal > 0 && Math.abs(sumaProductos - totalFinal) > 1.5) {
    advertencias.push(`La suma de productos ($${sumaProductos.toFixed(2)}) difiere del total del ticket ($${totalFinal.toFixed(2)}). Revisa las líneas antes de guardar.`);
  }

  return {
    tienda: normalizarTienda_(raw.tienda || ''),
    fecha: formatFecha_(raw.fecha) || formatFecha_(new Date()),
    total: totalFinal,
    metodo_pago: String(raw.metodo_pago || 'Débito'),
    categoria_general: String(raw.categoria_general || 'Súper'),
    es_despensa: raw.es_despensa !== false,
    advertencias,
    productos
  };
}

function analizarReciboServicioConGemini(base64Data, mimeType) {
  const prompt = `Analiza este recibo, factura o comprobante de pago de servicio en México y extrae JSON estricto:
{
  "servicio": "ej. Telmex, CFE, OOAPAS, Colegiatura, Bait, Coppel, etc.",
  "monto": 0.00,
  "fecha_limite": "YYYY-MM-DD o vacío si no aparece",
  "fecha_emision": "YYYY-MM-DD o vacío",
  "estado_sugerido": "pagado o por_pagar",
  "notas": "referencia, periodo o folio breve"
}
Usa punto decimal.`;
  const raw = llamarGeminiMultimodal_(prompt, base64Data, mimeType);
  return {
    servicio: String(raw.servicio || '').trim(),
    monto: round2_(parseNumero_(raw.monto)),
    fecha_limite: formatFecha_(raw.fecha_limite),
    fecha_emision: formatFecha_(raw.fecha_emision),
    estado_sugerido: raw.estado_sugerido === 'pagado' ? 'pagado' : 'por_pagar',
    notas: String(raw.notas || '').trim()
  };
}

function analizarFotoGasolinaConGemini(base64Data, mimeType) {
  const prompt = `Analiza esta foto relacionada con una carga de gasolina en México (puede ser un ticket de gasolinera, la pantalla de la bomba o el tablero/odómetro del vehículo) y devuelve JSON estricto:
{
  "tipo_imagen": "ticket | bomba | odometro",
  "gasolinera": "nombre comercial de la estación si aparece (ej. Pemex, Mobil, Shell, BP, G500, OXXO Gas, Repsol, Costco) o vacío",
  "fecha": "YYYY-MM-DD o vacío",
  "litros": 0.00,
  "total_pagado": 0.00,
  "precio_litro": 0.00,
  "odometro_km": 0,
  "notas": "tipo de gasolina (Magna/Regular/Premium) o detalle útil"
}
Si un dato no aparece en la foto, pon 0 o "". Usa punto decimal.`;
  const raw = llamarGeminiMultimodal_(prompt, base64Data, mimeType);
  return {
    tipo_imagen: String(raw.tipo_imagen || 'ticket'),
    gasolinera: String(raw.gasolinera || '').trim(),
    fecha: formatFecha_(raw.fecha),
    litros: round2_(parseNumero_(raw.litros)),
    total_pagado: round2_(parseNumero_(raw.total_pagado)),
    precio_litro: round2_(parseNumero_(raw.precio_litro)),
    odometro_km: round2_(parseNumero_(raw.odometro_km)),
    notas: String(raw.notas || '').trim()
  };
}

/* ==================== MOTOR DE RENDIMIENTO DE GASOLINA ==================== */

/**
 * Calcula rendimiento real Full-to-Full por vehículo y asigna cada ciclo
 * a la gasolinera de la carga anterior (el combustible realmente consumido).
 */
function calcularMetricasGasolina_(rawRows) {
  const porVehiculo = {};
  const ultimosOdometros = {};
  const vehiculosSet = new Set(VEHICULOS_DEFAULT);

  rawRows.forEach((r, idx) => {
    const veh = r.vehiculo || VEHICULOS_DEFAULT[0];
    vehiculosSet.add(veh);
    if (!porVehiculo[veh]) porVehiculo[veh] = [];
    porVehiculo[veh].push(Object.assign({ _order: idx }, r));
  });

  const cargasProcesadas = [];
  const comparativaPorVehiculo = {};
  const ultimoRendimientoPorVehiculo = {};
  const mejorEstacionPorVehiculo = {};

  Object.keys(porVehiculo).forEach(veh => {
    const lista = porVehiculo[veh].sort((a, b) => {
      if (a.fecha !== b.fecha) return a.fecha < b.fecha ? -1 : 1;
      if (a.odometroFinal !== b.odometroFinal) return a.odometroFinal - b.odometroFinal;
      return a._order - b._order;
    });

    let ultimoOdo = 0;
    let ultimoLlenoOdo = 0;
    let estacionTanque = '';
    let precioLitroTanque = 0;
    let litrosParciales = 0;
    let gastoParcial = 0;
    let estacionesEnCiclo = new Set();

    const mapEst = {};
    const ensureEst = nombre => {
      const key = nombre || 'Sin especificar';
      if (!mapEst[key]) {
        mapEst[key] = {
          gasolinera: key,
          cargas: 0,
          ciclosMedidos: 0,
          totalGastado: 0,
          totalLitros: 0,
          kmCiclos: 0,
          litrosCiclos: 0,
          costoCiclos: 0
        };
      }
      return mapEst[key];
    };

    lista.forEach(c => {
      const estCarga = ensureEst(c.gasolinera);
      estCarga.cargas += 1;
      estCarga.totalGastado = round2_(estCarga.totalGastado + c.totalPagado);
      estCarga.totalLitros = round2_(estCarga.totalLitros + c.litros);

      const odoIniEfectivo = c.odometroInicial > 0 ? c.odometroInicial : ultimoOdo;
      const kmDesdeAnterior = (c.odometroFinal > odoIniEfectivo && odoIniEfectivo > 0)
        ? round2_(c.odometroFinal - odoIniEfectivo)
        : (c.kmRecorridos > 0 ? round2_(c.kmRecorridos) : 0);

      let kmPorLitro = 0;
      let costoPorKm = 0;
      let kmCiclo = 0;
      let litrosCiclo = 0;
      let gasolineraEvaluada = '';
      let estadoMedicion = 'parcial';

      if (c.esLleno) {
        if (ultimoLlenoOdo > 0 && c.odometroFinal > ultimoLlenoOdo) {
          // Ciclo Full-to-Full exacto: el combustible quemado es el que estaba en el tanque
          kmCiclo = round2_(c.odometroFinal - ultimoLlenoOdo);
          litrosCiclo = round2_(litrosParciales + c.litros);
          if (litrosCiclo > 0 && kmCiclo > 0) {
            kmPorLitro = round2_(kmCiclo / litrosCiclo);
            const esEstacionUnica = estacionesEnCiclo.size === 1 && estacionTanque;
            if (esEstacionUnica) {
              gasolineraEvaluada = estacionTanque;
              estadoMedicion = 'medido';
              const costoRealCiclo = precioLitroTanque > 0
                ? round2_(litrosCiclo * precioLitroTanque)
                : round2_(gastoParcial + c.totalPagado);
              costoPorKm = round2_(costoRealCiclo / kmCiclo);

              const stEval = ensureEst(estacionTanque);
              stEval.ciclosMedidos += 1;
              stEval.kmCiclos = round2_(stEval.kmCiclos + kmCiclo);
              stEval.litrosCiclos = round2_(stEval.litrosCiclos + litrosCiclo);
              stEval.costoCiclos = round2_(stEval.costoCiclos + costoRealCiclo);
            } else {
              gasolineraEvaluada = 'Mezcla de estaciones';
              estadoMedicion = 'mezcla';
              costoPorKm = round2_((gastoParcial + c.totalPagado) / kmCiclo);
            }
          }
        } else if (c.odometroInicial > 0 && c.odometroFinal > c.odometroInicial && c.litros > 0) {
          // Primera carga llena con odómetro inicial explícito
          kmCiclo = round2_(c.odometroFinal - c.odometroInicial);
          litrosCiclo = round2_(c.litros);
          kmPorLitro = round2_(kmCiclo / litrosCiclo);
          costoPorKm = round2_(c.totalPagado / kmCiclo);
          gasolineraEvaluada = c.gasolinera;
          estadoMedicion = 'inicial_ref';

          const stEval = ensureEst(c.gasolinera);
          stEval.ciclosMedidos += 1;
          stEval.kmCiclos = round2_(stEval.kmCiclos + kmCiclo);
          stEval.litrosCiclos = round2_(stEval.litrosCiclos + litrosCiclo);
          stEval.costoCiclos = round2_(stEval.costoCiclos + c.totalPagado);
        } else {
          estadoMedicion = 'base_lleno';
        }

        // Reiniciar estado para el siguiente tanque lleno
        if (c.odometroFinal > 0) {
          ultimoLlenoOdo = c.odometroFinal;
          estacionTanque = c.gasolinera;
          precioLitroTanque = c.precioLitro;
          litrosParciales = 0;
          gastoParcial = 0;
          estacionesEnCiclo = new Set(c.gasolinera ? [c.gasolinera] : []);
        }
      } else {
        // Carga parcial: acumular para no distorsionar el próximo lleno
        if (ultimoLlenoOdo > 0) {
          litrosParciales = round2_(litrosParciales + c.litros);
          gastoParcial = round2_(gastoParcial + c.totalPagado);
          if (c.gasolinera) estacionesEnCiclo.add(c.gasolinera);
          estadoMedicion = 'parcial_acumulado';
        } else {
          estadoMedicion = 'parcial_sin_base';
        }
      }

      if (c.odometroFinal > 0) {
        ultimoOdo = c.odometroFinal;
        ultimosOdometros[veh] = c.odometroFinal;
      }

      if (kmPorLitro > 0) {
        ultimoRendimientoPorVehiculo[veh] = {
          kmPorLitro,
          costoPorKm,
          gasolinera: gasolineraEvaluada || c.gasolinera,
          vehiculo: veh,
          fecha: c.fecha,
          kmCiclo,
          litrosCiclo
        };
      }

      cargasProcesadas.push({
        id: c.id,
        fecha: c.fecha,
        vehiculo: veh,
        gasolinera: c.gasolinera,
        odometroInicial: odoIniEfectivo,
        odometroFinal: c.odometroFinal,
        kmRecorridos: kmDesdeAnterior,
        litros: c.litros,
        precioLitro: round2_(c.precioLitro),
        totalPagado: round2_(c.totalPagado),
        tanqueLleno: c.tanqueLleno,
        kmPorLitro,
        costoPorKm,
        kmCiclo,
        litrosCiclo,
        gasolineraEvaluada,
        estadoMedicion,
        linkFoto: c.linkFoto,
        notas: c.notas
      });
    });

    const comparativa = Object.values(mapEst).map(st => {
      const precioPromedioLitro = st.totalLitros > 0 ? round2_(st.totalGastado / st.totalLitros) : 0;
      const promedioKmL = st.litrosCiclos > 0 ? round2_(st.kmCiclos / st.litrosCiclos) : 0;
      const promedioCostoKm = st.kmCiclos > 0
        ? round2_(st.costoCiclos / st.kmCiclos)
        : (promedioKmL > 0 && precioPromedioLitro > 0 ? round2_(precioPromedioLitro / promedioKmL) : 0);
      const confiabilidad = st.ciclosMedidos >= 3 ? 'Alta' : (st.ciclosMedidos === 2 ? 'Media' : (st.ciclosMedidos === 1 ? 'Inicial' : 'Sin medir'));
      return {
        gasolinera: st.gasolinera,
        cargas: st.cargas,
        ciclosMedidos: st.ciclosMedidos,
        totalGastado: round2_(st.totalGastado),
        totalLitros: round2_(st.totalLitros),
        precioPromedioLitro,
        promedioKmL,
        promedioCostoKm,
        confiabilidad
      };
    }).sort((a, b) => {
      if (a.promedioCostoKm > 0 && b.promedioCostoKm > 0) {
        if (a.promedioCostoKm !== b.promedioCostoKm) return a.promedioCostoKm - b.promedioCostoKm;
        return b.promedioKmL - a.promedioKmL;
      }
      if (a.promedioCostoKm > 0) return -1;
      if (b.promedioCostoKm > 0) return 1;
      return a.precioPromedioLitro - b.precioPromedioLitro;
    });

    comparativaPorVehiculo[veh] = comparativa;

    const medidas = comparativa.filter(x => x.promedioKmL > 0);
    if (medidas.length > 0) {
      const mejorCosto = medidas[0];
      const mejorKmL = [...medidas].sort((a, b) => b.promedioKmL - a.promedioKmL)[0];
      const peorCosto = medidas[medidas.length - 1];
      const ahorroPor500Km = medidas.length > 1
        ? round2_((peorCosto.promedioCostoKm - mejorCosto.promedioCostoKm) * 500)
        : 0;
      mejorEstacionPorVehiculo[veh] = {
        mejorCosto,
        mejorKmL,
        peorCosto: medidas.length > 1 ? peorCosto : null,
        ahorroPor500Km
      };
    } else {
      mejorEstacionPorVehiculo[veh] = null;
    }
  });

  cargasProcesadas.sort((a, b) => (a.fecha !== b.fecha ? (a.fecha < b.fecha ? 1 : -1) : b.odometroFinal - a.odometroFinal));

  return {
    vehiculos: Array.from(vehiculosSet),
    cargasGasolina: cargasProcesadas,
    ultimosOdometros,
    ultimoRendimientoPorVehiculo,
    comparativaPorVehiculo,
    mejorEstacionPorVehiculo
  };
}

/* ==================== LECTURA PRINCIPAL ==================== */

function obtenerDatosIniciales() {
  const ss = getSS_();
  const mesActual = getMesActualKey_();

  // 1. Ingresos
  const shIng = ss.getSheetByName('Ingresos');
  const ingresos = [];
  let totalIngresosMes = 0;
  if (shIng && shIng.getLastRow() > 1) {
    shIng.getRange(2, 1, shIng.getLastRow() - 1, 6).getValues().forEach(r => {
      if (!r[0] && !r[3]) return;
      const fecha = formatFecha_(r[1]);
      const monto = parseNumero_(r[4]);
      if (fecha.startsWith(mesActual)) totalIngresosMes += monto;
      ingresos.push({
        id: String(r[0]),
        fecha,
        quincena: String(r[2] || ''),
        concepto: String(r[3] || ''),
        monto: round2_(monto),
        notas: String(r[5] || '')
      });
    });
  }

  // 2. Gastos Diarios
  const shGas = ss.getSheetByName('Gastos_Diarios');
  const gastos = [];
  const gastosPorCategoria = {};
  let totalGastosMes = 0;
  let gastoGasolinaMes = 0;
  if (shGas && shGas.getLastRow() > 1) {
    shGas.getRange(2, 1, shGas.getLastRow() - 1, 8).getValues().forEach(r => {
      if (!r[0] && !r[4]) return;
      const fecha = formatFecha_(r[1]);
      const cat = String(r[3] || 'Otros').trim();
      const monto = parseNumero_(r[5]);
      if (fecha.startsWith(mesActual)) {
        totalGastosMes += monto;
        gastosPorCategoria[cat] = round2_((gastosPorCategoria[cat] || 0) + monto);
        if (cat.toLowerCase().includes('gasolina')) gastoGasolinaMes += monto;
      }
      gastos.push({
        id: String(r[0]),
        fecha,
        hora: String(r[2] || ''),
        categoria: cat,
        concepto: String(r[4] || ''),
        monto: round2_(monto),
        metodoPago: String(r[6] || ''),
        notas: String(r[7] || '')
      });
    });
  }

  // 3. Pagos Fijos (respetando col 10 = Evento_Calendar_ID, usando col 11 = Link_Comprobante si existe)
  const shFij = ss.getSheetByName('Pagos_Fijos');
  const pagosFijos = [];
  let apartadoFijos = 0;
  if (shFij && shFij.getLastRow() > 1) {
    const numCols = Math.max(10, Math.min(shFij.getLastColumn(), 11));
    shFij.getRange(2, 1, shFij.getLastRow() - 1, numCols).getValues().forEach(r => {
      if (!r[0] && !r[1]) return;
      const montoEstimado = parseNumero_(r[5]);
      const montoReal = parseNumero_(r[6]);
      const estado = String(r[7] || 'Pendiente');
      if (estado.toLowerCase() !== 'pagado') apartadoFijos += (montoReal > 0 ? montoReal : montoEstimado);
      const col10 = String(r[9] || '').trim();
      const col11 = numCols >= 11 ? String(r[10] || '').trim() : '';
      const linkComprobante = col11.startsWith('http') ? col11 : (col10.startsWith('http') ? col10 : '');
      pagosFijos.push({
        id: String(r[0]),
        servicio: String(r[1] || ''),
        periodicidad: String(r[2] || ''),
        diaCorte: String(r[3] || ''),
        diaLimite: String(r[4] || ''),
        montoEstimado: round2_(montoEstimado),
        montoReal: round2_(montoReal),
        estado,
        ultimaFechaPago: formatFecha_(r[8]),
        linkComprobante
      });
    });
  }

  // 4. Deudas
  const shDeu = ss.getSheetByName('Deudas');
  const deudas = [];
  let deudaTotalRestante = 0;
  let minimosDeuda = 0;
  if (shDeu && shDeu.getLastRow() > 1) {
    shDeu.getRange(2, 1, shDeu.getLastRow() - 1, 11).getValues().forEach(r => {
      if (!r[0] && !r[1]) return;
      const saldoActual = parseNumero_(r[4]);
      const pagoMinimo = parseNumero_(r[6]);
      const estado = String(r[9] || 'Activa');
      if (estado.toLowerCase() === 'activa') {
        deudaTotalRestante += saldoActual;
        minimosDeuda += pagoMinimo;
      }
      deudas.push({
        id: String(r[0]),
        acreedor: String(r[1] || ''),
        tipo: String(r[2] || ''),
        saldoInicial: round2_(parseNumero_(r[3])),
        saldoActual: round2_(saldoActual),
        tasaInteres: round2_(parseNumero_(r[5])),
        pagoMinimo: round2_(pagoMinimo),
        estado,
        notas: String(r[10] || '')
      });
    });
  }

  // 5. Control de Gasolina (motor Full-to-Full por vehículo)
  const shCtrlGas = ss.getSheetByName('Control_Gasolina');
  const rawCargasGas = [];
  if (shCtrlGas && shCtrlGas.getLastRow() > 1) {
    shCtrlGas.getRange(2, 1, shCtrlGas.getLastRow() - 1, 15).getValues().forEach(r => {
      if (!r[0] || String(r[0]).trim() === '') return;
      const litros = parseNumero_(r[7]);
      const totalPagado = parseNumero_(r[9]);
      const precioLitro = litros > 0 ? (totalPagado / litros) : parseNumero_(r[8]);
      const tanqueLleno = String(r[10] || 'No').trim();
      rawCargasGas.push({
        id: String(r[0]).trim(),
        fecha: formatFecha_(r[1]),
        vehiculo: String(r[2] || VEHICULOS_DEFAULT[0]).trim(),
        gasolinera: String(r[3] || '').trim(),
        odometroInicial: parseNumero_(r[4]),
        odometroFinal: parseNumero_(r[5]),
        kmRecorridos: parseNumero_(r[6]),
        litros: round2_(litros),
        precioLitro: round2_(precioLitro),
        totalPagado: round2_(totalPagado),
        tanqueLleno,
        esLleno: tanqueLleno.toLowerCase().startsWith('s'),
        linkFoto: String(r[13] || '').trim(),
        notas: String(r[14] || '').trim()
      });
    });
  }
  const gasData = calcularMetricasGasolina_(rawCargasGas);

  // 6. Tickets_Super + Detalle_Despensa (Comparador multi-tienda + Historial editable)
  const shTck = ss.getSheetByName('Tickets_Super');
  const mapTickets = {};
  if (shTck && shTck.getLastRow() > 1) {
    const tckCols = Math.min(Math.max(shTck.getLastColumn(), 6), 7);
    shTck.getRange(2, 1, shTck.getLastRow() - 1, tckCols).getValues().forEach(r => {
      const id = String(r[0] || '').trim();
      if (!id) return;
      // Soportar filas viejas con desfase de columnas
      const col4 = String(r[4] || '').trim();
      const col5 = String(r[5] || '').trim();
      const col6 = tckCols >= 7 ? String(r[6] || '').trim() : '';
      let linkFoto = '';
      let notas = '';
      if (col4.startsWith('http')) {
        linkFoto = col4;
        notas = col5;
      } else if (col5.startsWith('http')) {
        linkFoto = col5;
        notas = col6 || col4;
      } else {
        notas = col5 || col4;
      }
      mapTickets[id] = {
        id,
        fecha: formatFecha_(r[1]),
        tienda: normalizarTienda_(r[2]),
        total: round2_(parseNumero_(r[3])),
        linkFoto,
        notas,
        productos: []
      };
    });
  }

  const shDet = ss.getSheetByName('Detalle_Despensa');
  const mapProductos = {};
  const mapTiendas = {};
  const gastoSuperCategoria = {};
  if (shDet && shDet.getLastRow() > 1) {
    shDet.getRange(2, 1, shDet.getLastRow() - 1, 11).getValues().forEach(r => {
      const idItem = String(r[0] || '').trim();
      const idTicket = String(r[1] || '').trim();
      const fecha = formatFecha_(r[2]);
      const tienda = normalizarTienda_(r[3]);
      const prodTicket = String(r[4] || '').trim();
      const prodStd = String(r[5] || prodTicket).trim();
      if (!prodStd) return;

      const categoria = normalizarCategoriaSuper_(r[6]);
      const cantidad = parseNumero_(r[7]);
      const unidad = String(r[8] || 'pza').trim() || 'pza';
      const precioUnit = parseNumero_(r[9]);
      const importe = parseNumero_(r[10]);

      // Adjuntar producto a su ticket para poder editarlo después
      if (idTicket) {
        if (!mapTickets[idTicket]) {
          mapTickets[idTicket] = { id: idTicket, fecha, tienda, total: 0, linkFoto: '', notas: '', productos: [] };
        }
        mapTickets[idTicket].productos.push({
          id: idItem,
          nombre_ticket: prodTicket || prodStd,
          nombre_estandar: prodStd,
          categoria,
          cantidad: round2_(cantidad),
          unidad,
          precio_unitario: round2_(precioUnit),
          importe: round2_(importe)
        });
      }

      if (fecha.startsWith(mesActual)) {
        gastoSuperCategoria[categoria] = round2_((gastoSuperCategoria[categoria] || 0) + importe);
      }

      // Ignorar líneas canceladas/negativas en el comparador de precios
      if (cantidad <= 0 || importe <= 0 || precioUnit <= 0) return;

      // Acumulado por tienda
      if (!mapTiendas[tienda]) {
        mapTiendas[tienda] = { tienda, ticketsSet: new Set(), totalGastado: 0, articulos: 0, productosGanados: 0 };
      }
      if (idTicket) mapTiendas[tienda].ticketsSet.add(idTicket);
      mapTiendas[tienda].totalGastado = round2_(mapTiendas[tienda].totalGastado + importe);
      mapTiendas[tienda].articulos += 1;

      // Acumulado por producto + desglose por tienda
      const key = normalizarTexto_(prodStd);
      if (!mapProductos[key]) {
        mapProductos[key] = {
          key,
          producto: prodStd,
          categoria,
          unidad,
          veces: 0,
          mejorPrecio: precioUnit,
          mejorTienda: tienda,
          peorPrecio: precioUnit,
          peorTienda: tienda,
          ultimoPrecio: precioUnit,
          ultimaTienda: tienda,
          ultimaFecha: fecha,
          tiendasMap: {}
        };
      }
      const p = mapProductos[key];
      p.veces += 1;
      if (categoria && categoria !== 'Hogar / Otros') p.categoria = categoria;
      if (precioUnit < p.mejorPrecio) { p.mejorPrecio = precioUnit; p.mejorTienda = tienda; }
      if (precioUnit > p.peorPrecio) { p.peorPrecio = precioUnit; p.peorTienda = tienda; }
      if (!p.ultimaFecha || fecha >= p.ultimaFecha) {
        p.ultimaFecha = fecha;
        p.ultimoPrecio = precioUnit;
        p.ultimaTienda = tienda;
      }

      if (!p.tiendasMap[tienda]) {
        p.tiendasMap[tienda] = {
          tienda,
          compras: 0,
          sumaPrecio: 0,
          mejorPrecio: precioUnit,
          ultimoPrecio: precioUnit,
          ultimaFecha: fecha
        };
      }
      const tp = p.tiendasMap[tienda];
      tp.compras += 1;
      tp.sumaPrecio += precioUnit;
      if (precioUnit < tp.mejorPrecio) tp.mejorPrecio = precioUnit;
      if (!tp.ultimaFecha || fecha >= tp.ultimaFecha) {
        tp.ultimaFecha = fecha;
        tp.ultimoPrecio = precioUnit;
      }
    });
  }

  const comparadorPrecios = Object.values(mapProductos).map(p => {
    const porTienda = Object.values(p.tiendasMap).map(t => ({
      tienda: t.tienda,
      compras: t.compras,
      mejorPrecio: round2_(t.mejorPrecio),
      ultimoPrecio: round2_(t.ultimoPrecio),
      promedio: round2_(t.sumaPrecio / t.compras),
      ultimaFecha: t.ultimaFecha
    })).sort((a, b) => a.ultimoPrecio - b.ultimoPrecio);

    if (porTienda.length > 1 && mapTiendas[porTienda[0].tienda]) {
      mapTiendas[porTienda[0].tienda].productosGanados += 1;
    }

    const mejorActual = porTienda[0];
    const peorActual = porTienda[porTienda.length - 1];
    const ahorroPotencial = porTienda.length > 1 ? round2_(peorActual.ultimoPrecio - mejorActual.ultimoPrecio) : 0;
    const ahorroPct = (porTienda.length > 1 && peorActual.ultimoPrecio > 0)
      ? Math.round((ahorroPotencial / peorActual.ultimoPrecio) * 100)
      : 0;

    return {
      key: p.key,
      producto: p.producto,
      categoria: p.categoria,
      unidad: p.unidad,
      veces: p.veces,
      mejorPrecio: round2_(mejorActual ? mejorActual.ultimoPrecio : p.mejorPrecio),
      mejorTienda: mejorActual ? mejorActual.tienda : p.mejorTienda,
      mejorPrecioHistorico: round2_(p.mejorPrecio),
      peorPrecio: round2_(peorActual ? peorActual.ultimoPrecio : p.peorPrecio),
      peorTienda: peorActual ? peorActual.tienda : p.peorTienda,
      ahorroPotencial,
      ahorroPct,
      ultimoPrecio: round2_(p.ultimoPrecio),
      ultimaTienda: p.ultimaTienda,
      ultimaFecha: p.ultimaFecha,
      numTiendas: porTienda.length,
      porTienda
    };
  }).sort((a, b) => b.numTiendas - a.numTiendas || b.veces - a.veces || a.producto.localeCompare(b.producto));

  const resumenTiendas = Object.values(mapTiendas).map(t => ({
    tienda: t.tienda,
    tickets: t.ticketsSet.size,
    totalGastado: round2_(t.totalGastado),
    articulos: t.articulos,
    productosGanados: t.productosGanados,
    ticketPromedio: t.ticketsSet.size > 0 ? round2_(t.totalGastado / t.ticketsSet.size) : round2_(t.totalGastado)
  })).sort((a, b) => b.productosGanados - a.productosGanados || b.totalGastado - a.totalGastado);

  const ticketsRecientes = Object.values(mapTickets)
    .map(t => {
      if (!t.total && t.productos.length) {
        t.total = round2_(t.productos.reduce((s, p) => s + p.importe, 0));
      }
      return t;
    })
    .sort((a, b) => (a.fecha !== b.fecha ? (a.fecha < b.fecha ? 1 : -1) : (a.id < b.id ? 1 : -1)))
    .slice(0, 30);

  // 7. Lista de Súper (con soporte para múltiples listas de compras en col 10)
  const shLista = ss.getSheetByName('Lista_Super');
  const listaSuper = [];
  const listasSet = new Set(getListasCustom_());
  if (shLista && shLista.getLastRow() > 1) {
    const lCols = Math.max(9, Math.min(shLista.getLastColumn(), 10));
    shLista.getRange(2, 1, shLista.getLastRow() - 1, lCols).getValues().forEach(r => {
      if (!r[0] && !r[1]) return;
      const prod = String(r[1] || '').trim();
      const ref = mapProductos[normalizarTexto_(prod)];
      const nombreLista = (lCols >= 10 && String(r[9] || '').trim()) ? String(r[9]).trim() : DEFAULT_LISTA_SUPER;
      listasSet.add(nombreLista);
      const precioRef = ref ? round2_(ref.mejorPrecio) : 0;
      const tiendaRef = ref ? ref.mejorTienda : 'Sin historial';
      listaSuper.push({
        id: String(r[0]),
        producto: prod,
        categoria: normalizarCategoriaSuper_(r[2] || (ref ? ref.categoria : 'Hogar / Otros')),
        cantidad: parseNumero_(r[3]) || 1,
        unidad: String(r[4] || 'pza'),
        estado: String(r[5] || 'Falta'),
        tiendaSugerida: precioRef > 0 ? tiendaRef : String(r[6] || 'Sin historial'),
        precioEstimado: precioRef > 0 ? precioRef : round2_(parseNumero_(r[7])),
        notas: String(r[8] || ''),
        lista: nombreLista
      });
    });
  }

  const diaHoy = parseInt(Utilities.formatDate(new Date(), getTZ_(), 'dd'), 10);
  const diferenciaNeta = round2_(totalIngresosMes - totalGastosMes);
  const apartadoTotal = round2_(apartadoFijos + minimosDeuda);

  ingresos.reverse();
  gastos.reverse();

  return {
    mesActual,
    quincenaActual: diaHoy <= 15 ? 'Q1' : 'Q2',
    categoriasSuper: CATEGORIAS_SUPER,
    resumen: {
      totalIngresosMes: round2_(totalIngresosMes),
      totalGastosMes: round2_(totalGastosMes),
      diferenciaNeta,
      apartadoFijos: round2_(apartadoFijos),
      minimosDeuda: round2_(minimosDeuda),
      apartadoTotal,
      saldoDisponibleReal: round2_(diferenciaNeta - apartadoTotal),
      deudaTotalRestante: round2_(deudaTotalRestante),
      gastoGasolinaMes: round2_(gastoGasolinaMes)
    },
    gastosPorCategoria,
    ingresos: ingresos.slice(0, 30),
    gastos: gastos.slice(0, 50),
    pagosFijos,
    deudas,
    gasData,
    superData: {
      listasNombres: Array.from(listasSet),
      listaSuper,
      comparadorPrecios,
      resumenTiendas,
      gastoSuperCategoria,
      ticketsRecientes
    }
  };
}

/* ==================== ACCIONES INGRESOS / GASTOS ==================== */

function registrarGasto(datos) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Gastos_Diarios');
  const now = new Date();
  const fecha = formatFecha_(datos.fecha) || formatFecha_(now);
  const hora = Utilities.formatDate(now, getTZ_(), 'HH:mm');
  sh.appendRow([
    generarId_('GAS'),
    fecha,
    hora,
    datos.categoria || 'Otros',
    String(datos.concepto || '').trim(),
    round2_(parseNumero_(datos.monto)),
    datos.metodoPago || 'Débito',
    String(datos.notas || '')
  ]);
  return obtenerDatosIniciales();
}

function eliminarGasto(id) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Gastos_Diarios');
  if (sh && sh.getLastRow() > 1) {
    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
    for (let i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][0]) === String(id)) {
        sh.deleteRow(i + 2);
        break;
      }
    }
  }
  return obtenerDatosIniciales();
}

function registrarIngreso(datos) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Ingresos');
  sh.appendRow([
    generarId_('ING'),
    formatFecha_(datos.fecha) || formatFecha_(new Date()),
    datos.quincena || 'Q1',
    String(datos.concepto || '').trim(),
    round2_(parseNumero_(datos.monto)),
    String(datos.notas || '')
  ]);
  return obtenerDatosIniciales();
}

/* ==================== ACCIONES TICKETS Y DESPENSA ==================== */

function coincideConLista_(nomStd, nomTicket, itemLista) {
  const nLista = normalizarTexto_(itemLista);
  if (!nLista || nLista.length < 3) return false;
  const nStd = normalizarTexto_(nomStd);
  const nTck = normalizarTexto_(nomTicket);
  if (nStd.includes(nLista) || nLista.includes(nStd)) return true;
  if (nTck && (nTck.includes(nLista) || nLista.includes(nTck))) return true;
  // Coincidencia por palabras clave significativas (>= 4 letras)
  const palabrasLista = nLista.split(' ').filter(w => w.length >= 4);
  if (palabrasLista.length > 0) {
    const todasPresentes = palabrasLista.every(w => nStd.includes(w) || nTck.includes(w));
    if (todasPresentes) return true;
  }
  return false;
}

function guardarTicketEscaneado(datos) {
  const ss = getSS_();
  const fecha = formatFecha_(datos.fecha) || formatFecha_(new Date());
  const tienda = normalizarTienda_(datos.tienda || 'Ticket');
  const categoria = String(datos.categoria_general || 'Súper').trim();
  const metodoPago = String(datos.metodoPago || 'Débito').trim();
  const productos = (Array.isArray(datos.productos) ? datos.productos : [])
    .filter(p => String(p.nombre_estandar || p.nombre_ticket || '').trim() && parseNumero_(p.cantidad) > 0);
  const sumaProds = round2_(productos.reduce((s, p) => {
    const cant = parseNumero_(p.cantidad) || 1;
    const pUnit = parseNumero_(p.precio_unitario);
    const imp = parseNumero_(p.importe) || round2_(cant * pUnit);
    return s + imp;
  }, 0));
  const total = round2_(parseNumero_(datos.total) || sumaProds);
  const idTicket = generarId_('TCK');

  let linkFoto = '';
  if (datos.fotoBase64) {
    const safeTienda = tienda.replace(/[^a-zA-Z0-9_-]/g, '_');
    linkFoto = subirArchivoADrive_(datos.fotoBase64, `Ticket_${safeTienda}_${fecha}.jpg`, datos.fotoMime || 'image/jpeg');
  }

  // 1. Gastos_Diarios
  const shGas = ss.getSheetByName('Gastos_Diarios');
  if (shGas) {
    const now = new Date();
    const hora = Utilities.formatDate(now, getTZ_(), 'HH:mm');
    shGas.appendRow([
      generarId_('GAS'),
      fecha,
      hora,
      categoria,
      `Compra ${tienda}`,
      total,
      metodoPago,
      `Ticket ${idTicket} | ${productos.length} art.${linkFoto ? ' | ' + linkFoto : ''}`
    ]);
  }

  // 2. Tickets_Super (6 columnas exactas: ID_Ticket, Fecha, Tienda, Total, Link_Foto_Drive, Notas)
  const shTck = ss.getSheetByName('Tickets_Super');
  if (shTck) {
    shTck.appendRow([
      idTicket,
      fecha,
      tienda,
      total,
      linkFoto,
      `${productos.length} art. | ${metodoPago} | Escaneado con Gemini`
    ]);
  }

  // 3. Detalle_Despensa + Auto-check en Lista_Super
  const shDet = ss.getSheetByName('Detalle_Despensa');
  const shLista = ss.getSheetByName('Lista_Super');
  const listaRows = (shLista && shLista.getLastRow() > 1)
    ? shLista.getRange(2, 1, shLista.getLastRow() - 1, 6).getValues()
    : [];

  let marcadosComprados = 0;

  productos.forEach(p => {
    const nomTicket = String(p.nombre_ticket || p.nombre_estandar || '').trim();
    const nomStd = String(p.nombre_estandar || nomTicket).trim();
    const catItem = normalizarCategoriaSuper_(p.categoria);
    const cant = round2_(parseNumero_(p.cantidad) || 1);
    const unidad = String(p.unidad || 'pza').trim() || 'pza';
    let pUnit = round2_(parseNumero_(p.precio_unitario));
    let imp = round2_(parseNumero_(p.importe));
    if (imp <= 0 && pUnit > 0) imp = round2_(cant * pUnit);
    if (pUnit <= 0 && imp > 0 && cant > 0) pUnit = round2_(imp / cant);

    if (shDet && nomStd) {
      shDet.appendRow([
        generarId_('ITM'),
        idTicket,
        fecha,
        tienda,
        nomTicket,
        nomStd,
        catItem,
        cant,
        unidad,
        pUnit,
        imp
      ]);
    }

    if (shLista && nomStd) {
      for (let i = 0; i < listaRows.length; i++) {
        if (String(listaRows[i][5]).toLowerCase() === 'comprado') continue;
        if (coincideConLista_(nomStd, nomTicket, listaRows[i][1])) {
          shLista.getRange(i + 2, 6).setValue('Comprado');
          listaRows[i][5] = 'Comprado';
          marcadosComprados++;
        }
      }
    }
  });

  const estado = obtenerDatosIniciales();
  estado.marcadosComprados = marcadosComprados;
  estado.idTicketGuardado = idTicket;
  return estado;
}

/**
 * Permite corregir un ticket YA guardado: actualiza tienda, fecha, total,
 * reemplaza sus productos en Detalle_Despensa y sincroniza el monto en Gastos_Diarios.
 */
function actualizarTicketGuardado(datos) {
  const ss = getSS_();
  const idTicket = String(datos.id || '').trim();
  if (!idTicket) throw new Error('ID de ticket inválido.');

  const fecha = formatFecha_(datos.fecha) || formatFecha_(new Date());
  const tienda = normalizarTienda_(datos.tienda || 'Ticket');
  const productos = (Array.isArray(datos.productos) ? datos.productos : [])
    .filter(p => String(p.nombre_estandar || p.nombre_ticket || '').trim() && parseNumero_(p.cantidad) > 0);
  const sumaProds = round2_(productos.reduce((s, p) => {
    const cant = parseNumero_(p.cantidad) || 1;
    const pUnit = parseNumero_(p.precio_unitario);
    const imp = parseNumero_(p.importe) || round2_(cant * pUnit);
    return s + imp;
  }, 0));
  const total = round2_(parseNumero_(datos.total) || sumaProds);

  // 1. Actualizar fila en Tickets_Super
  const shTck = ss.getSheetByName('Tickets_Super');
  if (shTck && shTck.getLastRow() > 1) {
    const rows = shTck.getRange(2, 1, shTck.getLastRow() - 1, 6).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === idTicket) {
        const fila = i + 2;
        shTck.getRange(fila, 2).setValue(fecha);
        shTck.getRange(fila, 3).setValue(tienda);
        shTck.getRange(fila, 4).setValue(total);
        shTck.getRange(fila, 6).setValue(`${productos.length} art. | Editado`);
        break;
      }
    }
  }

  // 2. Reemplazar productos del ticket en Detalle_Despensa
  const shDet = ss.getSheetByName('Detalle_Despensa');
  if (shDet) {
    if (shDet.getLastRow() > 1) {
      const detRows = shDet.getRange(2, 1, shDet.getLastRow() - 1, 2).getValues();
      for (let i = detRows.length - 1; i >= 0; i--) {
        if (String(detRows[i][1]).trim() === idTicket) {
          shDet.deleteRow(i + 2);
        }
      }
    }
    productos.forEach(p => {
      const nomTicket = String(p.nombre_ticket || p.nombre_estandar || '').trim();
      const nomStd = String(p.nombre_estandar || nomTicket).trim();
      const catItem = normalizarCategoriaSuper_(p.categoria);
      const cant = round2_(parseNumero_(p.cantidad) || 1);
      const unidad = String(p.unidad || 'pza').trim() || 'pza';
      let pUnit = round2_(parseNumero_(p.precio_unitario));
      let imp = round2_(parseNumero_(p.importe));
      if (imp <= 0 && pUnit > 0) imp = round2_(cant * pUnit);
      if (pUnit <= 0 && imp > 0 && cant > 0) pUnit = round2_(imp / cant);
      shDet.appendRow([
        p.id || generarId_('ITM'),
        idTicket,
        fecha,
        tienda,
        nomTicket,
        nomStd,
        catItem,
        cant,
        unidad,
        pUnit,
        imp
      ]);
    });
  }

  // 3. Sincronizar monto/fecha/concepto en Gastos_Diarios si existe el gasto ligado
  const shGas = ss.getSheetByName('Gastos_Diarios');
  if (shGas && shGas.getLastRow() > 1) {
    const gasRows = shGas.getRange(2, 1, shGas.getLastRow() - 1, 8).getValues();
    for (let i = 0; i < gasRows.length; i++) {
      if (String(gasRows[i][7] || '').includes(idTicket)) {
        const fila = i + 2;
        shGas.getRange(fila, 2).setValue(fecha);
        shGas.getRange(fila, 5).setValue(`Compra ${tienda}`);
        shGas.getRange(fila, 6).setValue(total);
        break;
      }
    }
  }

  return obtenerDatosIniciales();
}

function eliminarTicketGuardado(idTicket) {
  const ss = getSS_();
  const id = String(idTicket || '').trim();
  if (!id) throw new Error('ID de ticket inválido.');

  const shTck = ss.getSheetByName('Tickets_Super');
  if (shTck && shTck.getLastRow() > 1) {
    const rows = shTck.getRange(2, 1, shTck.getLastRow() - 1, 1).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][0]).trim() === id) shTck.deleteRow(i + 2);
    }
  }

  const shDet = ss.getSheetByName('Detalle_Despensa');
  if (shDet && shDet.getLastRow() > 1) {
    const rows = shDet.getRange(2, 2, shDet.getLastRow() - 1, 1).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][0]).trim() === id) shDet.deleteRow(i + 2);
    }
  }

  const shGas = ss.getSheetByName('Gastos_Diarios');
  if (shGas && shGas.getLastRow() > 1) {
    const rows = shGas.getRange(2, 8, shGas.getLastRow() - 1, 1).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][0] || '').includes(id)) {
        shGas.deleteRow(i + 2);
        break;
      }
    }
  }

  return obtenerDatosIniciales();
}

/* ==================== ACCIONES SERVICIOS / PAGOS FIJOS / DEUDAS ==================== */

function registrarReciboServicio(datos) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Pagos_Fijos');
  const fechaHoy = formatFecha_(new Date());
  const monto = round2_(parseNumero_(datos.monto));
  const servicio = String(datos.servicio || 'Servicio').trim();
  const yaPagado = datos.accion === 'pagado';

  if (sh) asegurarColumnaHeader_(sh, 11, 'Link_Comprobante');

  let linkDoc = '';
  if (datos.archivoBase64) {
    const ext = (datos.archivoMime || '').includes('pdf') ? 'pdf' : 'jpg';
    linkDoc = subirArchivoADrive_(
      datos.archivoBase64,
      `Servicio_${servicio.replace(/[^a-zA-Z0-9_-]/g, '_')}_${fechaHoy}.${ext}`,
      datos.archivoMime || 'image/jpeg'
    );
  }

  let encontrado = false;
  let nombreRealServicio = servicio;
  if (sh && sh.getLastRow() > 1) {
    const data = sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues();
    const nBuscado = normalizarTexto_(servicio);
    for (let i = 0; i < data.length; i++) {
      const idMatch = datos.id && String(data[i][0]) === String(datos.id);
      const nomMatch = !datos.id && nBuscado && normalizarTexto_(data[i][1]).includes(nBuscado);
      if (idMatch || nomMatch) {
        const fila = i + 2;
        nombreRealServicio = String(data[i][1] || servicio);
        if (yaPagado) {
          sh.getRange(fila, 7).setValue(monto > 0 ? monto : parseNumero_(data[i][5]));
          sh.getRange(fila, 8).setValue('Pagado');
          sh.getRange(fila, 9).setValue(fechaHoy);
        } else {
          if (monto > 0) sh.getRange(fila, 6).setValue(monto);
          sh.getRange(fila, 8).setValue('Pendiente');
          if (datos.fechaLimite && datos.fechaLimite.length >= 10) {
            sh.getRange(fila, 5).setValue(parseInt(datos.fechaLimite.slice(8, 10), 10));
          }
        }
        // Guardar comprobante en col 11 para NO sobreescribir Evento_Calendar_ID (col 10)
        if (linkDoc) sh.getRange(fila, 11).setValue(linkDoc);
        encontrado = true;
        break;
      }
    }
  }

  if (!encontrado && sh) {
    const diaLim = (datos.fechaLimite && datos.fechaLimite.length >= 10) ? parseInt(datos.fechaLimite.slice(8, 10), 10) : '';
    sh.appendRow([
      generarId_('FIJ'),
      servicio,
      'Mensual',
      '',
      diaLim,
      monto,
      yaPagado ? monto : 0,
      yaPagado ? 'Pagado' : 'Pendiente',
      yaPagado ? fechaHoy : '',
      '',
      linkDoc
    ]);
  }

  if (yaPagado && monto > 0) {
    registrarGasto({
      fecha: fechaHoy,
      categoria: 'Servicios',
      concepto: `Pago servicio: ${nombreRealServicio}`,
      monto,
      metodoPago: datos.metodoPago || 'Transferencia',
      notas: datos.notas || (linkDoc ? `Comprobante: ${linkDoc}` : '')
    });
  }

  return obtenerDatosIniciales();
}

function marcarPagoFijoPagado(id, montoReal) {
  return registrarReciboServicio({ id, monto: montoReal, accion: 'pagado' });
}

function registrarAbonoDeuda(id, montoAbono, liquidar) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Deudas');
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues();
  const abono = round2_(parseNumero_(montoAbono));
  let acreedor = '';

  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      const fila = i + 2;
      acreedor = String(data[i][1]);
      const nuevoSaldo = liquidar ? 0 : round2_(Math.max(0, parseNumero_(data[i][4]) - abono));
      sh.getRange(fila, 5).setValue(nuevoSaldo);
      if (liquidar || nuevoSaldo === 0) sh.getRange(fila, 10).setValue('Liquidada');
      break;
    }
  }
  if (acreedor && abono > 0) {
    registrarGasto({
      fecha: formatFecha_(new Date()),
      categoria: 'Deudas',
      concepto: `${liquidar ? 'Liquidación' : 'Abono'} deuda: ${acreedor}`,
      monto: abono,
      metodoPago: 'Transferencia',
      notas: `ID deuda: ${id}`
    });
  }
  return obtenerDatosIniciales();
}

/* ==================== ACCIONES GASOLINA ==================== */

function registrarCargaGasolina(datos) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Control_Gasolina');
  if (!sh) throw new Error('No se encontró la pestaña Control_Gasolina.');

  const fecha = formatFecha_(datos.fecha) || formatFecha_(new Date());
  const id = generarId_('COMB');
  const vehiculo = String(datos.vehiculo || VEHICULOS_DEFAULT[0]).trim();
  const gasolinera = String(datos.gasolinera || '').trim();
  const odoInicialManual = round2_(parseNumero_(datos.odometroInicial));
  const odoFinal = round2_(parseNumero_(datos.odometroFinal));
  const litros = round2_(parseNumero_(datos.litros));
  const totalPagado = round2_(parseNumero_(datos.totalPagado));
  const tanqueLleno = datos.tanqueLleno === 'Sí' ? 'Sí' : 'No';

  if (!gasolinera) throw new Error('Indica el nombre de la gasolinera.');
  if (litros <= 0) throw new Error('Los litros deben ser mayores a 0.');
  if (totalPagado <= 0) throw new Error('El total pagado debe ser mayor a 0.');
  if (odoFinal <= 0) throw new Error('Indica el odómetro actual (km).');
  if (odoInicialManual > 0 && odoFinal < odoInicialManual) {
    throw new Error('El odómetro actual no puede ser menor al odómetro inicial.');
  }

  let linkFoto = '';
  if (datos.fotoBase64) {
    linkFoto = subirArchivoADrive_(
      datos.fotoBase64,
      `Odometro_${vehiculo.replace(/[^a-zA-Z0-9_-]/g, '_')}_${fecha}_${odoFinal}km.jpg`,
      datos.fotoMime || 'image/jpeg'
    );
  }

  const filaDestino = encontrarSiguienteFilaVaciaColA_(sh, 2);

  // Verificar si ya existe alguna carga previa de este mismo vehículo
  let tieneCargaPreviaVehiculo = false;
  let odoPrevioVehiculo = 0;
  if (filaDestino > 2) {
    const prevRows = sh.getRange(2, 3, filaDestino - 2, 4).getValues();
    for (let i = prevRows.length - 1; i >= 0; i--) {
      if (String(prevRows[i][0] || '').trim() === vehiculo) {
        tieneCargaPreviaVehiculo = true;
        odoPrevioVehiculo = parseNumero_(prevRows[i][3]);
        break;
      }
    }
  }

  sh.getRange(filaDestino, 1).setValue(id);
  sh.getRange(filaDestino, 2).setValue(fecha);
  sh.getRange(filaDestino, 3).setValue(vehiculo);
  sh.getRange(filaDestino, 4).setValue(gasolinera);

  // Corregido: si es la 1ra carga de este vehículo (aunque sea fila > 2 con fórmula prellenada)
  // o si el usuario corrigió manualmente el odómetro inicial, escribirlo explícitamente.
  if (!tieneCargaPreviaVehiculo) {
    if (odoInicialManual > 0) {
      sh.getRange(filaDestino, 5).setValue(odoInicialManual);
    } else if (filaDestino === 2) {
      sh.getRange(filaDestino, 5).setValue(odoFinal);
    }
  } else if (odoInicialManual > 0 && Math.abs(odoInicialManual - odoPrevioVehiculo) > 0.01) {
    sh.getRange(filaDestino, 5).setValue(odoInicialManual);
  }

  sh.getRange(filaDestino, 6).setValue(odoFinal);
  sh.getRange(filaDestino, 8).setValue(litros);
  sh.getRange(filaDestino, 10).setValue(totalPagado);
  sh.getRange(filaDestino, 11).setValue(tanqueLleno);
  sh.getRange(filaDestino, 14).setValue(linkFoto);
  sh.getRange(filaDestino, 15).setValue(String(datos.notas || ''));

  if (datos.registrarEnGastos !== false && totalPagado > 0) {
    registrarGasto({
      fecha,
      categoria: 'Transporte/Gasolina',
      concepto: `Gasolina - ${gasolinera}`,
      monto: totalPagado,
      metodoPago: datos.metodoPago || 'Débito',
      notas: `${vehiculo} | ${litros} L | Odo: ${odoFinal} km | ID: ${id}`
    });
  }
  return obtenerDatosIniciales();
}

function eliminarCargaGasolina(id) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Control_Gasolina');
  if (sh && sh.getLastRow() > 1) {
    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
    for (let i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][0]).trim() === String(id).trim()) {
        // Limpiar valores sin destruir las fórmulas de las columnas calculadas
        const fila = i + 2;
        [1, 2, 3, 4, 6, 8, 10, 11, 14, 15].forEach(col => sh.getRange(fila, col).clearContent());
        if (!sh.getRange(fila, 5).getFormula()) sh.getRange(fila, 5).clearContent();
        break;
      }
    }
  }
  const shGas = ss.getSheetByName('Gastos_Diarios');
  if (shGas && shGas.getLastRow() > 1) {
    const notas = shGas.getRange(2, 8, shGas.getLastRow() - 1, 1).getValues();
    for (let i = notas.length - 1; i >= 0; i--) {
      if (String(notas[i][0] || '').includes(String(id))) {
        shGas.deleteRow(i + 2);
        break;
      }
    }
  }
  return obtenerDatosIniciales();
}

/* ==================== ACCIONES LISTAS DE COMPRAS (SÚPER) ==================== */

function buscarReferenciaProducto_(producto) {
  const ss = getSS_();
  const shDet = ss.getSheetByName('Detalle_Despensa');
  if (!shDet || shDet.getLastRow() <= 1) return null;
  const target = normalizarTexto_(producto);
  const porTienda = {};
  let catBest = 'Hogar / Otros';

  shDet.getRange(2, 1, shDet.getLastRow() - 1, 11).getValues().forEach(r => {
    const nom = normalizarTexto_(r[5] || r[4]);
    const cant = parseNumero_(r[7]);
    const precio = parseNumero_(r[9]);
    const imp = parseNumero_(r[10]);
    if (cant <= 0 || precio <= 0 || imp <= 0) return;
    if (nom === target || (target.length >= 4 && nom.includes(target))) {
      const tienda = normalizarTienda_(r[3]);
      const fecha = formatFecha_(r[2]);
      const cat = normalizarCategoriaSuper_(r[6]);
      if (cat !== 'Hogar / Otros') catBest = cat;
      if (!porTienda[tienda] || fecha >= porTienda[tienda].fecha) {
        porTienda[tienda] = { tienda, precio, fecha };
      }
    }
  });

  const opciones = Object.values(porTienda).sort((a, b) => a.precio - b.precio);
  if (!opciones.length) return null;
  return { tienda: opciones[0].tienda, precio: round2_(opciones[0].precio), categoria: catBest };
}

function crearListaSuper(nombreLista) {
  const nombre = String(nombreLista || '').trim();
  if (!nombre) throw new Error('Escribe un nombre para la lista.');
  const actuales = getListasCustom_();
  actuales.push(nombre);
  saveListasCustom_(actuales);
  return obtenerDatosIniciales();
}

function eliminarListaSuper(nombreLista) {
  const nombre = String(nombreLista || '').trim();
  if (!nombre || nombre === DEFAULT_LISTA_SUPER) {
    throw new Error('No se puede eliminar la lista principal.');
  }
  const actuales = getListasCustom_().filter(l => l !== nombre);
  saveListasCustom_(actuales);

  const ss = getSS_();
  const sh = ss.getSheetByName('Lista_Super');
  if (sh && sh.getLastRow() > 1 && sh.getLastColumn() >= 10) {
    const vals = sh.getRange(2, 10, sh.getLastRow() - 1, 1).getValues();
    for (let i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][0] || '').trim() === nombre) sh.deleteRow(i + 2);
    }
  }
  return obtenerDatosIniciales();
}

function agregarAListaSuper(datos) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Lista_Super');
  asegurarColumnaHeader_(sh, 10, 'Nombre_Lista');
  const prod = String(datos.producto || '').trim();
  if (!prod) throw new Error('Escribe un producto.');
  const nombreLista = String(datos.lista || DEFAULT_LISTA_SUPER).trim() || DEFAULT_LISTA_SUPER;
  const actuales = getListasCustom_();
  if (actuales.indexOf(nombreLista) === -1) {
    actuales.push(nombreLista);
    saveListasCustom_(actuales);
  }
  const ref = buscarReferenciaProducto_(prod);
  sh.appendRow([
    generarId_('SUP'),
    prod,
    normalizarCategoriaSuper_(datos.categoria || (ref ? ref.categoria : 'Hogar / Otros')),
    round2_(parseNumero_(datos.cantidad) || 1),
    String(datos.unidad || 'pza').trim() || 'pza',
    'Falta',
    ref ? ref.tienda : 'Sin historial',
    ref ? ref.precio : 0,
    String(datos.notas || '').trim(),
    nombreLista
  ]);
  return obtenerDatosIniciales();
}

function editarItemSuper(datos) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Lista_Super');
  if (!sh || sh.getLastRow() <= 1) return obtenerDatosIniciales();
  asegurarColumnaHeader_(sh, 10, 'Nombre_Lista');
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]) === String(datos.id)) {
      const fila = i + 2;
      const prod = String(datos.producto || '').trim();
      if (prod) sh.getRange(fila, 2).setValue(prod);
      if (datos.categoria) sh.getRange(fila, 3).setValue(normalizarCategoriaSuper_(datos.categoria));
      if (datos.cantidad !== undefined) sh.getRange(fila, 4).setValue(round2_(parseNumero_(datos.cantidad) || 1));
      if (datos.unidad) sh.getRange(fila, 5).setValue(String(datos.unidad).trim());
      if (datos.notas !== undefined) sh.getRange(fila, 9).setValue(String(datos.notas).trim());
      if (datos.lista) sh.getRange(fila, 10).setValue(String(datos.lista).trim());
      break;
    }
  }
  return obtenerDatosIniciales();
}

function cambiarEstadoItemSuper(id, nuevoEstado) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Lista_Super');
  if (!sh || sh.getLastRow() <= 1) return obtenerDatosIniciales();
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      sh.getRange(i + 2, 6).setValue(nuevoEstado);
      break;
    }
  }
  return obtenerDatosIniciales();
}

function eliminarItemSuper(id) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Lista_Super');
  if (!sh || sh.getLastRow() <= 1) return obtenerDatosIniciales();
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = data.length - 1; i >= 0; i--) {
    if (String(data[i][0]) === String(id)) {
      sh.deleteRow(i + 2);
      break;
    }
  }
  return obtenerDatosIniciales();
}

function limpiarCompradosSuper(nombreLista) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Lista_Super');
  if (!sh || sh.getLastRow() <= 1) return obtenerDatosIniciales();
  const lCols = Math.max(9, Math.min(sh.getLastColumn(), 10));
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, lCols).getValues();
  for (let i = data.length - 1; i >= 0; i--) {
    const esComp = String(data[i][5]).toLowerCase() === 'comprado';
    const listaItem = (lCols >= 10 && String(data[i][9] || '').trim()) ? String(data[i][9]).trim() : DEFAULT_LISTA_SUPER;
    if (esComp && (!nombreLista || listaItem === nombreLista)) {
      sh.deleteRow(i + 2);
    }
  }
  return obtenerDatosIniciales();
}
