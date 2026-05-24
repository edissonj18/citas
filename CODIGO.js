var SPREADSHEET_ID = '10DYWTO2pQFGFVDkyKOvCBMoFjuQZtOOhKyKwNHTcwm8';
var sheet = SpreadsheetApp.openById(SPREADSHEET_ID);

var CONFIG_CUPOS = {
  maxCitasPorDia: 30,
  maxPrimerasConsultas: 10,
  maxConsultasConsecutivas: 20,
  diasLaborables: [1, 2, 3, 4, 5]
};

var TIPOS_MATERNIDAD = [
  'Adolescente',
  'Alto Riesgo Prenatal Obstétrico',
  'Prenatal Diabetes',
  'Ginecología',
  'Siempre',
  'Perinatal'
];

var ECOGRAFIAS = [
  'Adolescentes',
  'Prenatal',
  'Diabetes',
  'Ginecológico',
  'Siempre',
  'De Consulta'
];

var PROCEDIMIENTOS = [
  'Citología Adolescente',
  'Citología Prenatal',
  'Citología Diabetes',
  'Citología Ginecológica',
  'Citología Siempre',
  'Citología Consulta',
  'Colocación de DIU',
  'Post Operados',
  'Implanol',
  'Método Anticonceptivo Oral',
  'Método Anticonceptivo Sayana',
  'Biopsia',
  'Plasma',
  '55 años y más'
];

function obtenerCatalogoCIE11() {
  return [
    {codigo:"QA00.9",descripcion:"CONTROL GINECOLOGICO",capitulo:"Ginecología"},
    {codigo:"GC40.0Z",descripcion:"CISTOCELE",capitulo:"Ginecología"},
    {codigo:"GB07.1",descripcion:"INFECCION VAGINAL",capitulo:"Ginecología"},
    {codigo:"N390",descripcion:"INFECCION DEL TRACTO URINARIO",capitulo:"Nefrología"},
    {codigo:"1A95.1",descripcion:"VIRUS PAPILOMA HUMANO",capitulo:"Infecciosas"},
    {codigo:"2E84.Z",descripcion:"MIOMATOSIS UTERINA",capitulo:"Ginecología"},
    {codigo:"GA30.00",descripcion:"CLIMATERIO",capitulo:"Ginecología"},
    {codigo:"ZE86.0",descripcion:"LEIOMATOSIS UTERINA",capitulo:"Ginecología"},
    {codigo:"N801",descripcion:"TUMOR COMPLEJO OVARIO",capitulo:"Ginecología"},
    {codigo:"GC71",descripcion:"HISTERECTOMIA TOTAL",capitulo:"Ginecología"},
    {codigo:"CAOC",descripcion:"QUISTE DE OVARIO",capitulo:"Ginecología"},
    {codigo:"GA18.6",descripcion:"OVARIO POLIQUISTICO",capitulo:"Endocrinología"},
    {codigo:"GA16.0",descripcion:"HIPERPLASIA ENDOMETRIAL",capitulo:"Ginecología"},
    {codigo:"GA16.Y",descripcion:"POLIPO ENDOMETRIAL",capitulo:"Ginecología"},
    {codigo:"FB51.Y",descripcion:"FIBROMATOSIS UTERINA",capitulo:"Ginecología"},
    {codigo:"MF3A",descripcion:"VAGINOSIS BACTERIANA",capitulo:"Ginecología"},
    {codigo:"1C62.0",descripcion:"ENFERMEDAD RETROVIRAL",capitulo:"Infecciosas"},
    {codigo:"GA20.3",descripcion:"SANGRADO UTERINO",capitulo:"Ginecología"},
    {codigo:"1A95",descripcion:"CONDILOMATOSIS VULVAR",capitulo:"Infecciosas"},
    {codigo:"GC40.0Z",descripcion:"PROLAPSO GENITAL TOTAL",capitulo:"Ginecología"},
    {codigo:"CAOC",descripcion:"QUISTE DE MAMARIO",capitulo:"Ginecología"},
    {codigo:"5A10",descripcion:"DIABETES MELLITUS TIPO I",capitulo:"Endocrinología"},
    {codigo:"5A11",descripcion:"DIABETES MELLITUS TIPO II",capitulo:"Endocrinología"},
    {codigo:"5A14",descripcion:"DIABETES GESTACIONAL",capitulo:"Endocrinología"},
    {codigo:"Z35.6",descripcion:"EMBARAZO CONTROL JUVENIL",capitulo:"Obstetricia"},
    {codigo:"O10.1",descripcion:"EMBARAZO HIPERTENSION ARTERIAL",capitulo:"Obstetricia"},
    {codigo:"O99.5",descripcion:"EMBARAZO ASMA BRONQUIAL",capitulo:"Obstetricia"},
    {codigo:"O99.0",descripcion:"EMBARAZO ANEMIA BAJA EN HEMOGLOBINA",capitulo:"Obstetricia"},
    {codigo:"O24.9",descripcion:"EMBARAZO DIABETES GESTACIONAL",capitulo:"Obstetricia"},
    {codigo:"O26.6",descripcion:"EMBARAZO HEPATITIS B",capitulo:"Obstetricia"},
    {codigo:"O15.6",descripcion:"EMBARAZO EPILEPSIA",capitulo:"Obstetricia"},
    {codigo:"O11",descripcion:"EMBARAZO VALVULA MITRAL",capitulo:"Obstetricia"},
    {codigo:"O35.8",descripcion:"EMBARAZO TOXOPLASMOSIS",capitulo:"Obstetricia"},
    {codigo:"O98.6",descripcion:"EMBARAZO MALARIA",capitulo:"Obstetricia"},
    {codigo:"O15.0",descripcion:"EMBARAZO PRIMO CONVULSION",capitulo:"Obstetricia"},
    {codigo:"JA80.Z",descripcion:"EMBARAZO MAS CONTROL",capitulo:"Obstetricia"},
    {codigo:"JA21",descripcion:"EMBARAZO MAS HIPERTENSION ARTERIAL CRONICA",capitulo:"Obstetricia"},
    {codigo:"JBOD.6",descripcion:"EMBARAZO MAS CESAREA ANTERIOR",capitulo:"Obstetricia"},
    {codigo:"GB07.1",descripcion:"EMBARAZO MAS INFECCION VAGINAL",capitulo:"Obstetricia"},
    {codigo:"N390",descripcion:"INFECCION DEL TRACTO URINARIO",capitulo:"Nefrología"},
    {codigo:"8A8.Z",descripcion:"EMBARAZO MAS EPILEPSIA",capitulo:"Obstetricia"},
    {codigo:"1C62.0",descripcion:"EMBARAZO MAS ENFERMEDAD RETROVIRAL",capitulo:"Obstetricia"},
    {codigo:"JA20.4",descripcion:"EMBARAZO MAS HIPERTENSION ARTERIAL GESTACIONAL",capitulo:"Obstetricia"},
    {codigo:"3A9.Z",descripcion:"EMBARAZO MAS ANEMIA",capitulo:"Obstetricia"},
    {codigo:"QA47.8",descripcion:"EMBARAZO MULTIPLE DOBLE",capitulo:"Obstetricia"},
    {codigo:"BD74.Z",descripcion:"EMBARAZO MAS INSUFICIENCIA VENOSA",capitulo:"Obstetricia"},
    {codigo:"1A95.1",descripcion:"EMBARAZO MAS VIRUS PAPILOMA HUMANO",capitulo:"Obstetricia"},
    {codigo:"7A45.Z",descripcion:"EMBARAZO MAS SINDROME ANTIFOSFO-LIPIDICO",capitulo:"Obstetricia"},
    {codigo:"CA23",descripcion:"EMBARAZO MAS ASMA BRONQUIAL",capitulo:"Obstetricia"},
    {codigo:"JA85.Y",descripcion:"EMBARAZO MAS TOXOPLASMOSIS",capitulo:"Obstetricia"},
    {codigo:"5A99.Z",descripcion:"EMBARAZO MAS HIPOTIROIDISMO",capitulo:"Obstetricia"},
    {codigo:"5A10",descripcion:"EMBARAZO MAS DIABETES MELLITUS TIPO I",capitulo:"Obstetricia"}
  ];
}

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Maternidad - MedCitas')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ========== CONVERSIÓN ROBUSTA DE FECHAS ==========
function normalizarFecha(valor) {
  if (!valor) return '';
  if (valor instanceof Date) {
    return Utilities.formatDate(valor, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  if (typeof valor === 'number') {
    if (valor > 40000 && valor < 60000) {
      var fecha = new Date((valor - 25569) * 86400000);
      return Utilities.formatDate(fecha, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    }
    return '';
  }
  var str = String(valor).trim();
  if (str === '') return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str;
  var partes = str.split(/[\/\-]/);
  if (partes.length === 3) {
    var dia = parseInt(partes[0], 10);
    var mes = parseInt(partes[1], 10);
    var anio = parseInt(partes[2], 10);
    if (!isNaN(dia) && !isNaN(mes) && !isNaN(anio)) {
      if (anio < 100) anio += 2000;
      if (mes >= 1 && mes <= 12 && dia >= 1 && dia <= 31) {
        return anio + '-' + String(mes).padStart(2, '0') + '-' + String(dia).padStart(2, '0');
      }
    }
  }
  var meses = ['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
  var strLower = str.toLowerCase().replace(/de /g, '').replace(/,/g, '');
  for (var m = 0; m < meses.length; m++) {
    if (strLower.indexOf(meses[m]) !== -1) {
      var diaStr = strLower.match(/\d+/);
      var anioStr = strLower.match(/\d{4}/);
      if (diaStr && anioStr) {
        var d = parseInt(diaStr[0], 10);
        var a = parseInt(anioStr[0], 10);
        if (d >= 1 && d <= 31 && a >= 2000) {
          return a + '-' + String(m + 1).padStart(2, '0') + '-' + String(d).padStart(2, '0');
        }
      }
    }
  }
  var dateObj = new Date(str);
  if (!isNaN(dateObj.getTime())) {
    return Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return str;
}

function migrarFechasCitas() {
  var hoja = sheet.getSheetByName('Citas');
  var datos = hoja.getDataRange().getValues();
  var cambios = 0;
  for (var i = 1; i < datos.length; i++) {
    var fechaNormalizada = normalizarFecha(datos[i][2]);
    if (fechaNormalizada === '' && datos[i][2] !== '') {
      hoja.getRange(i + 1, 3).setValue('');
      cambios++;
    } else if (fechaNormalizada && fechaNormalizada !== String(datos[i][2]).trim()) {
      hoja.getRange(i + 1, 3).setValue(fechaNormalizada);
      cambios++;
    }
  }
  hoja.getRange('C:C').setNumberFormat('@');
  return { success: true, message: 'Migración completada. ' + cambios + ' fechas corregidas.' };
}

// ========== PACIENTES ==========
function registrarPaciente(datos) {
  try {
    var hoja = sheet.getSheetByName('Pacientes');
    if (!datos.cedula || !datos.nombres || !datos.apellidos || !datos.fechaNacimiento || !datos.telefono)
      return { success: false, message: 'Complete los campos obligatorios (cédula, nombres, apellidos, fecha nac., teléfono).' };
    if (buscarPacientePorCedula(datos.cedula))
      return { success: false, message: 'Ya existe un paciente con esta cédula.' };
    
    var nroHistoria = (datos.nroHistoria && datos.nroHistoria.trim() !== '') ? datos.nroHistoria.trim() : '';
    if (nroHistoria !== '') {
      var pacientes = buscarPacientes('');
      for (var i = 0; i < pacientes.length; i++) {
        if (pacientes[i].nroHistoria === nroHistoria) {
          return { success: false, message: 'El N° de Historia ya está en uso.' };
        }
      }
    }

    var edad = calcularEdad(datos.fechaNacimiento);
    hoja.appendRow([
      datos.cedula.trim(), datos.nombres.trim(), datos.apellidos.trim(),
      datos.email ? datos.email.trim() : '', datos.telefono.trim(),
      datos.direccion ? datos.direccion.trim() : '', datos.fechaNacimiento,
      edad, datos.genero || '', nroHistoria, new Date()
    ]);
    return { success: true, message: 'Paciente registrado exitosamente.', nroHistoria: nroHistoria, edad: edad };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function actualizarPaciente(datos) {
  try {
    var hoja = sheet.getSheetByName('Pacientes');
    var pacientes = buscarPacientes('');
    var fila = -1;
    for (var i = 0; i < pacientes.length; i++) {
      if (pacientes[i].cedula === datos.cedula) {
        fila = i + 2;
        break;
      }
    }
    if (fila === -1) return { success: false, message: 'Paciente no encontrado.' };

    var nroHistoria = (datos.nroHistoria && datos.nroHistoria.trim() !== '') ? datos.nroHistoria.trim() : '';
    if (nroHistoria !== '') {
      for (var j = 0; j < pacientes.length; j++) {
        if (pacientes[j].cedula !== datos.cedula && pacientes[j].nroHistoria === nroHistoria) {
          return { success: false, message: 'El N° de Historia ya está en uso por otro paciente.' };
        }
      }
    }

    var edad = calcularEdad(datos.fechaNacimiento);
    hoja.getRange(fila, 2).setValue(datos.nombres.trim());
    hoja.getRange(fila, 3).setValue(datos.apellidos.trim());
    hoja.getRange(fila, 4).setValue(datos.email ? datos.email.trim() : '');
    hoja.getRange(fila, 5).setValue(datos.telefono.trim());
    hoja.getRange(fila, 6).setValue(datos.direccion ? datos.direccion.trim() : '');
    hoja.getRange(fila, 7).setValue(datos.fechaNacimiento);
    hoja.getRange(fila, 8).setValue(edad);
    hoja.getRange(fila, 9).setValue(datos.genero || '');
    hoja.getRange(fila, 10).setValue(nroHistoria);

    return { success: true, message: 'Paciente actualizado exitosamente.' };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function buscarPacientes(termino) {
  try {
    var hoja = sheet.getSheetByName('Pacientes');
    var datos = hoja.getDataRange().getValues();
    var resultados = [];
    if (datos.length <= 1) return [];
    var term = termino ? termino.toString().toLowerCase().trim() : '';
    for (var i = 1; i < datos.length; i++) {
      if (!datos[i][0] || String(datos[i][0]).trim() === '') continue;
      var ced = String(datos[i][0]).toLowerCase();
      var nom = String(datos[i][1]).toLowerCase();
      var ape = String(datos[i][2]).toLowerCase();
      var nc = nom + ' ' + ape;
      var tel = String(datos[i][4]);
      var hc = String(datos[i][9]).toLowerCase();
      if (!term || ced.indexOf(term) !== -1 || nom.indexOf(term) !== -1 || ape.indexOf(term) !== -1 || nc.indexOf(term) !== -1 || tel.indexOf(term) !== -1 || hc.indexOf(term) !== -1) {
        resultados.push({
          cedula: String(datos[i][0]).trim(),
          nombres: String(datos[i][1]).trim(),
          apellidos: String(datos[i][2]).trim(),
          nombreCompleto: String(datos[i][1]).trim() + ' ' + String(datos[i][2]).trim(),
          email: String(datos[i][3] || '').trim(),
          telefono: String(datos[i][4] || '').trim(),
          direccion: String(datos[i][5] || '').trim(),
          fechaNacimiento: String(datos[i][6] || ''),
          edad: datos[i][7] || 0,
          genero: String(datos[i][8] || '').trim(),
          nroHistoria: String(datos[i][9] || '').trim()
        });
      }
    }
    return resultados;
  } catch (e) { return []; }
}

function buscarPacientePorCedula(cedula) {
  if (!cedula) return null;
  var pacientes = buscarPacientes('');
  for (var i = 0; i < pacientes.length; i++) {
    if (pacientes[i].cedula === cedula) return pacientes[i];
  }
  return null;
}

function calcularEdad(fecha) {
  if (!fecha) return 0;
  var hoy = new Date(), nac = new Date(fecha + 'T00:00:00');
  var e = hoy.getFullYear() - nac.getFullYear();
  if (hoy.getMonth() < nac.getMonth() || (hoy.getMonth() === nac.getMonth() && hoy.getDate() < nac.getDate())) e--;
  return e;
}

function generarNumeroHistoria() {
  var hoja = sheet.getSheetByName('Pacientes');
  var datos = hoja.getDataRange().getValues();
  if (datos.length <= 1) return 'HC-000001';
  var ult = 0;
  for (var i = 1; i < datos.length; i++) {
    var hc = String(datos[i][9] || '');
    var n = parseInt(hc.replace(/[^0-9]/g, ''));
    if (!isNaN(n) && n > ult) ult = n;
  }
  return 'HC-' + String(ult + 1).padStart(6, '0');
}

// ========== CITAS ==========
function esDiaLaborable(fecha) {
  if (!fecha) return false;
  return CONFIG_CUPOS.diasLaborables.indexOf(new Date(fecha + 'T00:00:00').getDay()) !== -1;
}

function obtenerConteoCitasPorFecha(fecha) {
  var citas = obtenerCitas({ fecha: fecha });
  var prim = 0, cons = 0;
  for (var i = 0; i < citas.length; i++) {
    if (citas[i].estado !== 'Cancelada') {
      if (citas[i].tipoConsulta === 'primera') prim++; else cons++;
    }
  }
  return {
    total: prim + cons,
    primerasConsultas: prim,
    consultasConsecutivas: cons,
    disponiblesPrimeras: CONFIG_CUPOS.maxPrimerasConsultas - prim,
    disponiblesConsecutivas: CONFIG_CUPOS.maxConsultasConsecutivas - cons,
    disponiblesTotal: CONFIG_CUPOS.maxCitasPorDia - (prim + cons)
  };
}

function verificarDisponibilidad(fecha, hora, medico) {
  var hoja = sheet.getSheetByName('Citas');
  var datos = hoja.getDataRange().getValues();
  for (var i = 1; i < datos.length; i++) {
    if (normalizarFecha(datos[i][2]) === fecha && String(datos[i][3]).trim() === hora && String(datos[i][4]).trim() === medico && String(datos[i][6]).trim() !== 'Cancelada')
      return false;
  }
  return true;
}

function agendarCita(datos) {
  try {
    var hoja = sheet.getSheetByName('Citas');
    var paciente = buscarPacientePorCedula(datos.pacienteCedula);
    if (!paciente) return { success: false, message: 'Paciente no encontrado.' };
    if (!datos.tipoMaternidad || TIPOS_MATERNIDAD.indexOf(datos.tipoMaternidad) === -1)
      return { success: false, message: 'Seleccione un tipo de consulta válido.' };
    if (!datos.tipoConsulta || (datos.tipoConsulta !== 'primera' && datos.tipoConsulta !== 'consecutiva'))
      return { success: false, message: 'Indique si es Primera Vez o Sucesiva.' };
    if (!esDiaLaborable(datos.fecha))
      return { success: false, message: 'Solo se agenda de lunes a viernes.' };
    if (!verificarDisponibilidad(datos.fecha, datos.hora, datos.medico))
      return { success: false, message: 'El horario seleccionado no está disponible.' };

    var conteo = obtenerConteoCitasPorFecha(datos.fecha);
    if (conteo.total >= 30) return { success: false, message: 'Cupos totales llenos (30/30).' };
    if (datos.tipoConsulta === 'primera' && conteo.primerasConsultas >= 10) return { success: false, message: 'Cupos de primera vez llenos (10/10).' };
    if (datos.tipoConsulta === 'consecutiva' && conteo.consultasConsecutivas >= 20) return { success: false, message: 'Cupos de consulta sucesiva llenos (20/20).' };

    var id = generarID('CITA-');
    var fechaTexto = datos.fecha;
    
    hoja.appendRow([
      id, datos.pacienteCedula, fechaTexto,
      datos.hora, datos.medico, datos.motivo,
      'Pendiente', new Date(), datos.tipoConsulta, datos.tipoMaternidad
    ]);
    hoja.getRange('C:C').setNumberFormat('@');
    return { success: true, message: 'Cita agendada exitosamente.', id: id, tipo: datos.tipoConsulta };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function obtenerCitas(filtros) {
  filtros = filtros || {};
  var hoja = sheet.getSheetByName('Citas');
  var datos = hoja.getDataRange().getValues();
  var citas = [];
  if (datos.length <= 1) return [];
  
  for (var i = 1; i < datos.length; i++) {
    var pac = buscarPacientePorCedula(String(datos[i][1]));
    var fechaNormalizada = normalizarFecha(datos[i][2]);
    
    citas.push({
      id: String(datos[i][0] || ''),
      pacienteCedula: String(datos[i][1] || ''),
      nombrePaciente: pac ? pac.nombreCompleto : 'Desconocido',
      nroHistoria: pac ? pac.nroHistoria : 'N/A',
      fecha: fechaNormalizada,
      hora: String(datos[i][3] || ''),
      medico: String(datos[i][4] || ''),
      motivo: String(datos[i][5] || ''),
      estado: String(datos[i][6] || 'Pendiente'),
      tipoConsulta: String(datos[i][8] || ''),
      tipoMaternidad: String(datos[i][9] || '')
    });
  }
  
  if (filtros.fecha && filtros.fecha.trim() !== '') {
    citas = citas.filter(function(c) { return c.fecha === filtros.fecha; });
  }
  if (filtros.estado && filtros.estado.trim() !== '') {
    citas = citas.filter(function(c) { return c.estado === filtros.estado; });
  }
  citas.sort(function(a, b) {
    return new Date(b.fecha + 'T' + b.hora) - new Date(a.fecha + 'T' + a.hora);
  });
  return citas;
}

function cancelarCita(id) {
  var hoja = sheet.getSheetByName('Citas');
  var datos = hoja.getDataRange().getValues();
  for (var i = 1; i < datos.length; i++) {
    if (String(datos[i][0]) === id) {
      hoja.getRange(i + 1, 7).setValue('Cancelada');
      return { success: true, message: 'Cita cancelada.' };
    }
  }
  return { success: false, message: 'Cita no encontrada.' };
}

function completarCita(id) {
  var hoja = sheet.getSheetByName('Citas');
  var datos = hoja.getDataRange().getValues();
  for (var i = 1; i < datos.length; i++) {
    if (String(datos[i][0]) === id) {
      var fechaCita = new Date(normalizarFecha(datos[i][2]) + 'T' + String(datos[i][3]).trim());
      if (fechaCita > new Date()) {
        return { success: false, message: 'No se puede completar una cita futura.' };
      }
      hoja.getRange(i + 1, 7).setValue('Completada');
      return { success: true, message: 'Cita completada.' };
    }
  }
  return { success: false, message: 'Cita no encontrada.' };
}

function obtenerCitaPorID(id) {
  var citas = obtenerCitas({});
  for (var i = 0; i < citas.length; i++) {
    if (citas[i].id === id) return citas[i];
  }
  return null;
}

// ========== HISTORIAS CLÍNICAS ==========
function guardarHistoriaClinica(datos) {
  try {
    var hoja = sheet.getSheetByName('HistoriasClinicas');
    var id = generarID('HC-');
    var codigoCIE = datos.codigoCIE11 || '';
    var capitulo = '';
    if (codigoCIE) {
      var catalogo = obtenerCatalogoCIE11();
      var found = catalogo.find(function(d) { return d.codigo === codigoCIE; });
      if (found) capitulo = found.capitulo;
    }
    hoja.appendRow([
      id,
      datos.citaID || '',
      datos.pacienteCedula.trim(),
      datos.fecha || new Date(),
      datos.tipoMaternidad || '',
      datos.diagnostico || '',
      codigoCIE,
      capitulo,
      datos.ecografias ? datos.ecografias.join(', ') : '',
      datos.procedimientos ? datos.procedimientos.join(', ') : '',
      datos.medico || ''
    ]);
    return { success: true, message: 'Historia clínica guardada.', id: id };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function obtenerTodasLasHistorias(cedula) {
  if (!cedula || String(cedula).trim() === '') return [];
  var hoja = sheet.getSheetByName('HistoriasClinicas');
  if (!hoja) return [];
  var datos = hoja.getDataRange().getValues();
  if (datos.length <= 1) return [];
  var cedBuscada = String(cedula).trim().replace(/\s/g, '');
  var historial = [];
  for (var i = 1; i < datos.length; i++) {
    var celdaStr = String(datos[i][2]).trim().replace(/\s/g, '');
    if (celdaStr === cedBuscada) {
      historial.push({
        id: datos[i][0],
        citaID: datos[i][1],
        fecha: datos[i][3],
        tipoMaternidad: datos[i][4],
        diagnostico: datos[i][5],
        codigoCIE11: datos[i][6],
        capituloCIE11: datos[i][7],
        ecografias: datos[i][8] ? datos[i][8].split(', ') : [],
        procedimientos: datos[i][9] ? datos[i][9].split(', ') : [],
        medico: datos[i][10]
      });
    }
  }
  historial.sort(function(a, b) { return new Date(b.fecha) - new Date(a.fecha); });
  return historial;
}

function buscarDiagnosticoCIE11(termino) {
  var catalogo = obtenerCatalogoCIE11();
  var term = termino.toLowerCase();
  return catalogo.filter(function(d) {
    return d.descripcion.toLowerCase().indexOf(term) !== -1 || d.codigo.toLowerCase().indexOf(term) !== -1;
  });
}

// ========== MÉDICOS ==========
function obtenerMedicos() {
  var hoja = sheet.getSheetByName('Médicos');
  var datos = hoja.getDataRange().getValues();
  var medicos = [];
  for (var i = 1; i < datos.length; i++) {
    medicos.push({ nombre: String(datos[i][1]).trim(), especialidad: String(datos[i][2]).trim() });
  }
  return medicos;
}

function obtenerHorariosDisponibles(medico, fecha) {
  if (!fecha || !medico) return [];
  var hoy = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  if (fecha < hoy || !esDiaLaborable(fecha)) return [];
  var base = ['08:00','08:30','09:00','09:30','10:00','10:30','11:00','11:30','12:00',
              '14:00','14:30','15:00','15:30','16:00','16:30','17:00'];
  if (fecha === hoy) {
    var ahora = new Date();
    var ah = ahora.getHours(), am = ahora.getMinutes();
    base = base.filter(function(h) {
      var partes = h.split(':');
      return parseInt(partes[0]) > ah || (parseInt(partes[0]) === ah && parseInt(partes[1]) > am);
    });
  }
  var ocupados = obtenerCitas({ medico: medico, fecha: fecha })
    .filter(function(c) { return c.estado !== 'Cancelada'; })
    .map(function(c) { return c.hora; });
  return base.filter(function(h) { return ocupados.indexOf(h) === -1; });
}

// ========== ESTADÍSTICAS ==========
function obtenerEstadisticas() {
  var pacientes = buscarPacientes('');
  var citas = obtenerCitas({});
  var hoy = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var pendientes = citas.filter(function(c) { return c.estado === 'Pendiente' && c.fecha >= hoy; });
  pendientes.sort(function(a, b) {
    return new Date(a.fecha + 'T' + a.hora) - new Date(b.fecha + 'T' + b.hora);
  });
  return {
    totalPacientes: pacientes.length,
    citasHoy: citas.filter(function(c) { return c.fecha === hoy; }).length,
    citasPendientes: pendientes.length,
    citasCompletadas: citas.filter(function(c) { return c.estado === 'Completada'; }).length,
    citasCanceladas: citas.filter(function(c) { return c.estado === 'Cancelada'; }).length,
    proximasCitas: pendientes.slice(0, 10)
  };
}

function generarID(prefijo) {
  return prefijo + new Date().getTime().toString(36).toUpperCase() + Math.random().toString(36).substring(2, 7).toUpperCase();
}

// ========== REPORTES ==========
function agregarHistoria(arr, fila) {
  arr.push({
    pacienteCedula: String(fila[2]).trim(),
    diagnostico: fila[5],
    codigoCIE11: fila[6],
    ecografias: fila[8] ? fila[8].split(', ') : [],
    procedimientos: fila[9] ? fila[9].split(', ') : [],
    tipoMaternidad: fila[4],
    tipoConsulta: ''
  });
}

function ordenarTodos(conteo) {
  var arr = [];
  for (var key in conteo) {
    var item = conteo[key];
    arr.push({
      nombre: key,
      total: (item.primera || 0) + (item.sucesiva || 0),
      primera: item.primera || 0,
      sucesiva: item.sucesiva || 0
    });
  }
  arr.sort(function(a, b) { return b.total - a.total; });
  return arr;
}

function generarReporte(filtros) {
  try {
    var citas = obtenerCitas({});
    var citasFiltradas = [];
    var fechaInicio, fechaFin;

    if (filtros.fechaInicio && filtros.fechaFin) {
      fechaInicio = filtros.fechaInicio;
      fechaFin = filtros.fechaFin;
      citasFiltradas = citas.filter(function(c) {
        return c.fecha >= fechaInicio && c.fecha <= fechaFin;
      });
    } else if (filtros.mes && filtros.anio) {
      citasFiltradas = citas.filter(function(c) {
        var f = new Date(c.fecha + 'T00:00:00');
        return (f.getMonth() + 1) === parseInt(filtros.mes) && f.getFullYear() === parseInt(filtros.anio);
      });
    }

    var completadas = citasFiltradas.filter(function(c) { return c.estado === 'Completada'; });
    var canceladas = citasFiltradas.filter(function(c) { return c.estado === 'Cancelada'; });

    var hojaHC = sheet.getSheetByName('HistoriasClinicas');
    var datosHC = hojaHC.getDataRange().getValues();
    var historiasFiltradas = [];
    for (var i = 1; i < datosHC.length; i++) {
      var fHC = new Date(datosHC[i][3]);
      var strHC = Utilities.formatDate(fHC, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      if (filtros.fechaInicio && filtros.fechaFin) {
        if (strHC >= fechaInicio && strHC <= fechaFin) {
          agregarHistoria(historiasFiltradas, datosHC[i]);
        }
      } else if (filtros.mes && filtros.anio) {
        if ((fHC.getMonth() + 1) === parseInt(filtros.mes) && fHC.getFullYear() === parseInt(filtros.anio)) {
          agregarHistoria(historiasFiltradas, datosHC[i]);
        }
      }
    }

    var infoCitas = {};
    completadas.forEach(function(c) {
      infoCitas[c.pacienteCedula] = {
        tipoConsulta: c.tipoConsulta,
        tipoMaternidad: c.tipoMaternidad
      };
    });

    historiasFiltradas.forEach(function(h) {
      if (infoCitas[h.pacienteCedula]) {
        h.tipoConsulta = infoCitas[h.pacienteCedula].tipoConsulta;
        h.tipoMaternidad = infoCitas[h.pacienteCedula].tipoMaternidad;
      }
    });

    var pacientesPrimera = 0, pacientesSucesiva = 0;
    completadas.forEach(function(c) {
      if (c.tipoConsulta === 'primera') pacientesPrimera++;
      else pacientesSucesiva++;
    });

    var porTipo = {};
    TIPOS_MATERNIDAD.forEach(function(t) { porTipo[t] = { primera: 0, sucesiva: 0 }; });
    completadas.forEach(function(c) {
      if (porTipo[c.tipoMaternidad]) {
        if (c.tipoConsulta === 'primera') porTipo[c.tipoMaternidad].primera++;
        else porTipo[c.tipoMaternidad].sucesiva++;
      }
    });

    var ecoCount = {};
    var procCount = {};
    historiasFiltradas.forEach(function(h) {
      h.ecografias.forEach(function(eco) {
        if (!ecoCount[eco]) ecoCount[eco] = { primera: 0, sucesiva: 0 };
        if (h.tipoConsulta === 'primera') ecoCount[eco].primera++;
        else ecoCount[eco].sucesiva++;
      });
      h.procedimientos.forEach(function(proc) {
        if (!procCount[proc]) procCount[proc] = { primera: 0, sucesiva: 0 };
        if (h.tipoConsulta === 'primera') procCount[proc].primera++;
        else procCount[proc].sucesiva++;
      });
    });
    var todasEcografias = ordenarTodos(ecoCount);
    var todosProcedimientos = ordenarTodos(procCount);

    var diagGeneral = {};
    var diagPorTipo = {};
    TIPOS_MATERNIDAD.forEach(function(t) { diagPorTipo[t] = {}; });

    historiasFiltradas.forEach(function(h) {
      if (h.codigoCIE11) {
        var clave = h.codigoCIE11 + ' - ' + h.diagnostico;
        var esPrimera = (h.tipoConsulta === 'primera');

        if (!diagGeneral[clave]) diagGeneral[clave] = { total: 0, primera: 0, sucesiva: 0 };
        diagGeneral[clave].total++;
        if (esPrimera) diagGeneral[clave].primera++;
        else diagGeneral[clave].sucesiva++;

        var tipo = h.tipoMaternidad || 'Sin clasificar';
        if (!diagPorTipo[tipo]) diagPorTipo[tipo] = {};
        if (!diagPorTipo[tipo][clave]) diagPorTipo[tipo][clave] = { total: 0, primera: 0, sucesiva: 0 };
        diagPorTipo[tipo][clave].total++;
        if (esPrimera) diagPorTipo[tipo][clave].primera++;
        else diagPorTipo[tipo][clave].sucesiva++;
      }
    });

    var topDiagnosticos = [];
    for (var clave in diagGeneral) {
      var d = diagGeneral[clave];
      topDiagnosticos.push({ clave: clave, total: d.total, primera: d.primera, sucesiva: d.sucesiva });
    }
    topDiagnosticos.sort(function(a, b) { return b.total - a.total; });
    topDiagnosticos = topDiagnosticos.slice(0, 25);

    var diagnosticosPorTipo = {};
    for (var tipo in diagPorTipo) {
      var arr = [];
      for (var clave in diagPorTipo[tipo]) {
        var d = diagPorTipo[tipo][clave];
        arr.push({ clave: clave, total: d.total, primera: d.primera, sucesiva: d.sucesiva });
      }
      arr.sort(function(a, b) { return b.total - a.total; });
      diagnosticosPorTipo[tipo] = arr;
    }

    return {
      totalCompletadas: completadas.length,
      totalCanceladas: canceladas.length,
      pacientesPrimera: pacientesPrimera,
      pacientesSucesiva: pacientesSucesiva,
      porTipo: porTipo,
      ecografias: todasEcografias,
      procedimientos: todosProcedimientos,
      diagnosticos: topDiagnosticos,
      diagnosticosPorTipo: diagnosticosPorTipo
    };
  } catch (e) {
    return { error: e.toString() };
  }
}

// ========== TEST DE HISTORIAL ==========
function testHistorialClinico() {
  var cedula = '20029761';
  Logger.log('=== INICIANDO TEST DE HISTORIAL ===');
  Logger.log('Cédula buscada: ' + cedula);
  var historias = obtenerTodasLasHistorias(cedula);
  Logger.log('Cantidad de historias encontradas: ' + historias.length);
  if (historias.length === 0) {
    Logger.log('❌ No se encontraron historias.');
  } else {
    for (var i = 0; i < historias.length; i++) {
      var h = historias[i];
      Logger.log('--- Historia ' + (i+1) + ' ---');
      Logger.log('Fecha: ' + h.fecha);
      Logger.log('Tipo: ' + h.tipoMaternidad);
      Logger.log('Diagnóstico: ' + h.diagnostico);
      Logger.log('CIE-11: ' + h.codigoCIE11);
      Logger.log('Ecografías: ' + h.ecografias.join(', '));
      Logger.log('Procedimientos: ' + h.procedimientos.join(', '));
      Logger.log('Médico: ' + h.medico);
    }
    Logger.log('✅ Test completado exitosamente.');
  }
  return historias;
}