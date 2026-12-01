import React, { useState, useEffect } from 'react';
import * as XLSX from 'xlsx';
import { jsPDF } from 'jspdf';

// Logotipo vectorial institucional SENA
const LogoSENA = ({ size = 38 }) => (
  <svg width={size} height={size} viewBox="0 0 100 100" fill="none" xmlns="http://www.w3.org/2000/svg">
    <circle cx="50" cy="20" r="11" fill="#FF6C00" />
    <path d="M22 39H78L69 52H56V86H44V52H31L22 39Z" fill="#39A900" />
    <path d="M16 56L38 66V83L16 70V56ZM84 56L62 66V83L84 70V56Z" fill="#007832" />
  </svg>
);

const AREAS_DESTINO = [
  { id: 'Coordinación Misional', etiqueta: 'Misional', bandeja: 'MISIONAL', responsableDefault: 'Coord. Misional' },
  { id: 'FPI', etiqueta: 'FPI', bandeja: 'FPI', responsableDefault: 'Equipo FPI' },
  { id: 'Articula', etiqueta: 'Articula', bandeja: 'MISIONAL', responsableDefault: 'Subcoord. Articula' },
  { id: 'SGVA', etiqueta: 'SGVA', bandeja: 'MISIONAL', responsableDefault: 'Subcoord. SGVA' },
  { id: 'Industria', etiqueta: 'Industria', bandeja: 'MISIONAL', responsableDefault: 'Subcoord. Industria' },
  { id: 'MTT', etiqueta: 'MTT', bandeja: 'MISIONAL', responsableDefault: 'Subcoord. MTT' },
  { id: 'SOVA', etiqueta: 'SOVA', bandeja: 'MISIONAL', responsableDefault: 'Subcoord. SOVA' },
];

const USUARIOS_INICIALES = [
  { id: 1, usuario: 'sebas.dev', clave: '123', nombre: 'Sebas Sena (Admin)', correo: 'sebas.dev@sena.edu.co', rol: 'ADMIN', area: 'TODAS' },
  { id: 2, usuario: 'misional.fpi', clave: '123', nombre: 'Coord. Misional / FPI', correo: 'coord.misional@sena.edu.co', rol: 'COORDINADOR', area: 'TODAS' },
  { id: 3, usuario: 'articula.sena', clave: '123', nombre: 'Subcoord. Articula', correo: 'articula@sena.edu.co', rol: 'AREA', area: 'Articula' },
  { id: 4, usuario: 'sgva.sena', clave: '123', nombre: 'Subcoord. SGVA', correo: 'sgva@sena.edu.co', rol: 'AREA', area: 'SGVA' },
  { id: 5, usuario: 'industria.sena', clave: '123', nombre: 'Subcoord. Industria', correo: 'industria@sena.edu.co', rol: 'AREA', area: 'Industria' },
];

const DATOS_INICIALES = [
  {
    uid: 'UID-1001',
    id: 'RNS-2026-004698',
    tipo: 'D. Petición',
    remitente: 'SHEEYLA CAMILA URIBE TORRES',
    correoPeticionario: 'sheeylauribe@gmail.com',
    fechaRecepcion: '2026-11-24',
    asunto: 'Derecho de petición — proceso de matrícula vigencia 2026-1',
    descripcion: 'Cordial saludo. Solicito información sobre el estado de mi matrícula y el procedimiento para registrar retiro voluntario en la plataforma académica.',
    estado: 'Pendiente',
    bandeja: 'FPI',
    responsable: 'FPI',
    personaEncargada: 'Jorge Hernández',
    fechaPromesa: '2026-12-03',
    respuestaRedactada: '',
    remitidoPorArea: '',
    historial: ['24/11/2026 — Radicado ingresado a bandeja FPI'],
  },
  {
    uid: 'UID-1002',
    id: 'RNS-2026-004698',
    tipo: 'D. Petición',
    remitente: 'SHEEYLA CAMILA URIBE TORRES (ALCANCE)',
    correoPeticionario: 'sheeylauribe@gmail.com',
    fechaRecepcion: '2026-11-25',
    asunto: 'Alcance a radicado RNS-2026-004698 — soporte adicional de novedad',
    descripcion: 'Adjunto soporte complementario para revisión por parte de Coordinación Misional.',
    estado: 'Pendiente',
    bandeja: 'MISIONAL',
    responsable: 'Coordinación Misional',
    personaEncargada: 'Sandra Milena Andrade',
    fechaPromesa: '2026-12-04',
    respuestaRedactada: '',
    remitidoPorArea: '',
    historial: ['25/11/2026 — Ingresado a Coordinación Misional'],
  },
  {
    uid: 'UID-1003',
    id: 'RNS-2026-004833',
    tipo: 'Tutela',
    remitente: 'APRENDICES SISTEMAS GREMIOS UNIDOS',
    correoPeticionario: 'aprendiz.sistemas@gmail.com',
    fechaRecepcion: '2026-11-23',
    asunto: 'Tutela — validación de requisitos programa de formación',
    descripcion: 'Solicitamos revisión urgente de los requisitos y estado de postulación en el sistema institucional.',
    estado: 'En Trámite',
    bandeja: 'MISIONAL',
    responsable: 'Articula',
    personaEncargada: 'Ana Lucía',
    fechaPromesa: '2026-12-02',
    respuestaRedactada: '',
    remitidoPorArea: '',
    historial: ['23/11/2026 — Asignado en 1 clic a Subcoordinación Articula'],
  },
  {
    uid: 'UID-1004',
    id: 'RNS-2026-004712',
    tipo: 'PQR',
    remitente: 'VIRGINIA CASTRO',
    correoPeticionario: 'virlly25@gmail.com',
    fechaRecepcion: '2026-11-26',
    asunto: 'Solicitud de certificado de formación complementaria — Técnico en Sistemas',
    descripcion: 'Respetados señores SENA, solicito validación de juicios evaluativos y certificación del programa cursado.',
    estado: 'En Trámite',
    bandeja: 'MISIONAL',
    responsable: 'SGVA',
    personaEncargada: 'María González',
    fechaPromesa: '2026-12-06',
    respuestaRedactada: '',
    remitidoPorArea: '',
    historial: ['26/11/2026 — Asignado en 1 clic a Subcoordinación SGVA'],
  },
  {
    uid: 'UID-1005',
    id: 'RNS-2026-004510',
    tipo: 'PQR',
    remitente: 'FREDY DE JESÚS ARELLANO',
    correoPeticionario: 'salazardejesys@gmail.com',
    fechaRecepcion: '2026-11-18',
    asunto: 'Solicitud de retiro voluntario ficha 2675854',
    descripcion: 'Solicito confirmación de retiro voluntario y fecha de finalización de novedad en el sistema.',
    estado: 'Respondido',
    bandeja: 'FPI',
    responsable: 'FPI',
    personaEncargada: 'Sandra Ortiz',
    fechaPromesa: '2026-11-28',
    respuestaRedactada: '',
    remitidoPorArea: '',
    historial: ['27/11/2026 — Respuesta oficial emitida'],
  },
];

const esCasoFPI = (item) => {
  const resp = (item.responsable || '').trim().toUpperCase();
  const band = (item.bandeja || '').trim().toUpperCase();
  return band === 'FPI' || resp === 'FPI';
};

export default function App() {
  const [usuarios, setUsuarios] = useState(() => {
    const g = localStorage.getItem('sena_github_usuarios_v3');
    return g ? JSON.parse(g) : USUARIOS_INICIALES;
  });

  const [usuarioActual, setUsuarioActual] = useState(() => {
    const s = localStorage.getItem('sena_github_sesion_v3');
    return s ? JSON.parse(s) : null;
  });

  const [registros, setRegistros] = useState(() => {
    const d = localStorage.getItem('sena_github_registros_v3');
    return d ? JSON.parse(d) : DATOS_INICIALES;
  });

  // Centro de notificaciones entre áreas y Coordinación
  const [notificaciones, setNotificaciones] = useState(() => {
    const n = localStorage.getItem('sena_github_notifs_v3');
    return n ? JSON.parse(n) : [];
  });
  const [panelNotifsAbierto, setPanelNotifsAbierto] = useState(false);

  const [inputUsuario, setInputUsuario] = useState('');
  const [inputClave, setInputClave] = useState('');
  const [errorLogin, setErrorLogin] = useState('');
  const [vistaActiva, setVistaActiva] = useState('Panel General');
  const [uidSeleccionado, setUidSeleccionado] = useState('UID-1001');
  const [busqueda, setBusqueda] = useState('');
  const [filtroRapido, setFiltroRapido] = useState('TODOS'); // 'TODOS' | 'URGENTES' | 'REVISION'
  const [vistaPreviaOficio, setVistaPreviaOficio] = useState(false);
  const [mensajeToast, setMensajeToast] = useState('');
  const [plantillaSeleccionada, setPlantillaSeleccionada] = useState('AUTO');
  const [borradorEditable, setBorradorEditable] = useState('');
  const [incluirFirmaCoord, setIncluirFirmaCoord] = useState(true);

  const [nuevoNombre, setNuevoNombre] = useState('');
  const [nuevoUser, setNuevoUser] = useState('');
  const [nuevoRol, setNuevoRol] = useState('AREA');
  const [nuevaArea, setNuevaArea] = useState('Articula');

  useEffect(() => { localStorage.setItem('sena_github_registros_v3', JSON.stringify(registros)); }, [registros]);
  useEffect(() => { localStorage.setItem('sena_github_usuarios_v3', JSON.stringify(usuarios)); }, [usuarios]);
  useEffect(() => { localStorage.setItem('sena_github_notifs_v3', JSON.stringify(notificaciones)); }, [notificaciones]);

  const notificarToast = (texto) => {
    setMensajeToast(texto);
    setTimeout(() => setMensajeToast(''), 3500);
  };

  // =========================================================================
  // MOTOR DE RIESGO LEGAL Y SEMÁFORO PREDICTIVO
  // =========================================================================
  const calcularDiasRestantes = (fechaPromesa) => {
    if (!fechaPromesa) return 5;
    const hoy = new Date();
    hoy.setHours(0, 0, 0, 0);
    const limite = new Date(fechaPromesa + 'T00:00:00');
    if (isNaN(limite.getTime())) return 5;
    return Math.ceil((limite - hoy) / (1000 * 60 * 60 * 24));
  };

  const obtenerDiagnosticoRiesgo = (caso) => {
    if (caso.estado === 'Respondido' || caso.estado === 'Archivado') {
      return { nivel: 'CERRADO', etiqueta: 'Atendido', color: 'bg-[#39A900]/15 text-[#007832]', consejo: 'Trámite finalizado correctamente.' };
    }
    if (caso.estado === 'Respuesta en Revisión') {
      return {
        nivel: 'REVISION',
        etiqueta: 'Listo para Firma',
        color: 'bg-emerald-100 text-emerald-800 border border-emerald-300',
        consejo: `📩 Respuesta proyectada por ${caso.remitidoPorArea || caso.responsable}. Revisa el texto abajo y aprueba o descarga el PDF.`,
      };
    }
    const dias = calcularDiasRestantes(caso.fechaPromesa);
    if (dias < 0) {
      return {
        nivel: 'CRITICO',
        etiqueta: `Vencido (${Math.abs(dias)}d)`,
        color: 'bg-red-100 text-red-700 border border-red-200',
        consejo: '⚠️ Fuera de término legal. Requiere proyección inmediata y firma prioritaria hoy.',
      };
    }
    if (dias <= 2) {
      return {
        nivel: 'ALTO',
        etiqueta: dias === 0 ? 'Vence HOY' : `Vence en ${dias}d`,
        color: 'bg-[#FF6C00]/15 text-[#FF6C00] border border-[#FF6C00]/30',
        consejo: '⚡ Riesgo alto de vencimiento. Se recomienda usar plantilla rápida y remitir a firma.',
      };
    }
    return {
      nivel: 'NORMAL',
      etiqueta: `${dias}d hábiles`,
      color: 'bg-slate-100 text-slate-600',
      consejo: '✅ Dentro del plazo legal ordinario.',
    };
  };

  // =========================================================================
  // SESIÓN Y ADMINISTRACIÓN
  // =========================================================================
  const manejarLogin = (e) => {
    e.preventDefault();
    const encontrado = usuarios.find(
      (u) => u.usuario.toLowerCase() === inputUsuario.trim().toLowerCase() && u.clave === inputClave.trim()
    );
    if (!encontrado) {
      setErrorLogin('Usuario o contraseña incorrectos.');
      return;
    }
    setErrorLogin('');
    setUsuarioActual(encontrado);
    localStorage.setItem('sena_github_sesion_v3', JSON.stringify(encontrado));

    const visibles =
      encontrado.rol === 'AREA'
        ? registros.filter((r) => r.responsable.toLowerCase() === encontrado.area.toLowerCase())
        : registros;
    if (visibles.length > 0) setUidSeleccionado(visibles[0].uid);
    setVistaActiva(encontrado.rol === 'AREA' ? 'Comunicaciones Asignadas' : 'Panel General');
  };

  const cerrarSesion = () => {
    setUsuarioActual(null);
    setPanelNotifsAbierto(false);
    localStorage.removeItem('sena_github_sesion_v3');
  };

  const crearUsuario = (e) => {
    e.preventDefault();
    if (!nuevoNombre.trim() || !nuevoUser.trim()) return;
    const nuevo = {
      id: Date.now(),
      usuario: nuevoUser.trim().toLowerCase(),
      clave: '123',
      nombre: nuevoNombre.trim(),
      correo: `${nuevoUser.trim().toLowerCase()}@sena.edu.co`,
      rol: nuevoRol,
      area: nuevoRol === 'AREA' ? nuevaArea : 'TODAS',
    };
    setUsuarios([...usuarios, nuevo]);
    setNuevoNombre('');
    setNuevoUser('');
    notificarToast(`Perfil ${nuevo.usuario} creado`);
  };

  const eliminarUsuario = (id) => {
    if (id === 1) return;
    setUsuarios(usuarios.filter((u) => u.id !== id));
    notificarToast('Usuario eliminado');
  };

  const restaurarPiloto = () => {
    if (window.confirm('¿Restaurar los registros de demostración y limpiar notificaciones?')) {
      localStorage.removeItem('sena_github_registros_v3');
      localStorage.removeItem('sena_github_notifs_v3');
      setRegistros(DATOS_INICIALES);
      setNotificaciones([]);
      setUidSeleccionado(DATOS_INICIALES[0].uid);
      notificarToast('Datos restaurados');
    }
  };

  // =========================================================================
  // IMPORTAR / EXPORTAR EXCEL
  // =========================================================================
  const limpiarFechaExcel = (valor) => {
    if (!valor) return new Date().toISOString().split('T')[0];
    if (typeof valor === 'number') {
      const fecha = new Date((valor - 25569) * 86400 * 1000);
      return fecha.toISOString().split('T')[0];
    }
    const texto = String(valor).trim();
    if (texto.includes('/')) {
      const [dia, mes, anio] = texto.split('/');
      if (anio && mes && dia) return `${anio.slice(0, 4)}-${mes.padStart(2, '0')}-${dia.padStart(2, '0')}`;
    }
    return texto.slice(0, 10);
  };

  const manejarCargaExcel = (evento) => {
    const archivo = evento.target.files[0];
    if (!archivo) return;
    const lector = new FileReader();
    lector.onload = (e) => {
      const libro = XLSX.read(e.target.result, { type: 'binary' });
      const primeraHoja = libro.Sheets[libro.SheetNames[0]];
      const filasCrudas = XLSX.utils.sheet_to_json(primeraHoja);
      const filasValidas = filasCrudas.filter((fila) => fila['Asunto'] || fila['ID']);

      const baseTimestamp = Date.now();
      const datosLimpios = filasValidas.map((fila, index) => {
        const buscar = (palabra) => {
          const clave = Object.keys(fila).find((k) => k.trim().toLowerCase().includes(palabra.toLowerCase()));
          return clave ? fila[clave] : '';
        };
        const asuntoTexto = String(buscar('asunto') || 'Solicitud General').trim();
        const estRaw = String(buscar('estado') || 'Pendiente').trim();
        let estadoNorm = 'Pendiente';
        if (estRaw.toLowerCase().includes('respondido') || estRaw.toLowerCase().includes('con respuesta')) estadoNorm = 'Respondido';
        else if (estRaw.toLowerCase().includes('trámite') || estRaw.toLowerCase().includes('tramite')) estadoNorm = 'En Trámite';
        else if (estRaw.toLowerCase().includes('archivado')) estadoNorm = 'Archivado';

        let tipoDetectado = 'Correo Inst.';
        const aUp = asuntoTexto.toUpperCase();
        if (aUp.includes('TUTELA')) tipoDetectado = 'Tutela';
        else if (aUp.includes('DERECHO DE PETICI') || aUp.includes('D. PETICI')) tipoDetectado = 'D. Petición';
        else if (aUp.includes('PQR') || aUp.includes('QUEJA')) tipoDetectado = 'PQR';
        else if (aUp.includes('OFICIO')) tipoDetectado = 'Oficio';

        const respTexto = String(buscar('responsable') || 'Coordinación Misional').trim();
        const bandejaExcel = String(buscar('bandeja') || '').trim().toUpperCase();
        const perteneceAFPI = bandejaExcel === 'FPI' || respTexto.toUpperCase() === 'FPI';

        return {
          uid: `UID-${baseTimestamp}-${index}`,
          id: String(buscar('id') || `RNS-2026-${String(index + 1).padStart(6, '0')}`).trim(),
          tipo: tipoDetectado,
          remitente: String(buscar('remitente') || 'Ciudadano / Aprendiz').trim(),
          correoPeticionario: String(buscar('correo') || '').trim(),
          fechaRecepcion: limpiarFechaExcel(buscar('recepcion')),
          asunto: asuntoTexto,
          descripcion: String(buscar('descripcion') || asuntoTexto).trim(),
          estado: estadoNorm,
          bandeja: perteneceAFPI ? 'FPI' : 'MISIONAL',
          responsable: perteneceAFPI ? 'FPI' : respTexto,
          personaEncargada: String(buscar('encargado') || respTexto).trim(),
          fechaPromesa: limpiarFechaExcel(buscar('promesa')),
          respuestaRedactada: String(buscar('observacion') || '').trim(),
          remitidoPorArea: '',
          historial: [`Cargado desde archivo ${archivo.name}`],
        };
      });

      if (datosLimpios.length > 0) {
        setRegistros(datosLimpios);
        setUidSeleccionado(datosLimpios[0].uid);
        notificarToast(`${datosLimpios.length} registros importados correctamente`);
      }
    };
    lector.readAsBinaryString(archivo);
  };

  const exportarExcelActualizado = () => {
    const filas = registros.map((item) => ({
      'ID': item.id,
      'Bandeja': esCasoFPI(item) ? 'FPI' : 'MISIONAL',
      'Tipo': item.tipo,
      'Fecha Recepcion': item.fechaRecepcion,
      'Remitente': item.remitente,
      'Asunto': item.asunto,
      'Estado': item.estado,
      'Responsable': item.responsable,
      'Encargado': item.personaEncargada,
      'Fecha promesa': item.fechaPromesa,
      'Observaciones': item.respuestaRedactada,
    }));
    const hoja = XLSX.utils.json_to_sheet(filas);
    const libro = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(libro, hoja, 'Gestion_SENA');
    XLSX.writeFile(libro, `SENA_Misional_${new Date().toISOString().split('T')[0]}.xlsx`);
    notificarToast('Archivo Excel descargado');
  };

  // =========================================================================
  // ASIGNACIÓN EN 1 CLIC Y NOTIFICACIÓN BIDIRECCIONAL
  // =========================================================================
  const asignarAreaEnUnClic = (caso, areaObj) => {
    const hoy = new Date().toLocaleDateString('es-CO');
    setRegistros((prev) =>
      prev.map((f) =>
        f.uid === caso.uid
          ? {
              ...f,
              responsable: areaObj.id,
              bandeja: areaObj.bandeja,
              personaEncargada: areaObj.responsableDefault,
              estado: f.estado === 'Pendiente' ? 'En Trámite' : f.estado,
              historial: [`${hoy} — Asignado a ${areaObj.id} por ${usuarioActual.nombre}`, ...(f.historial || [])],
            }
          : f
      )
    );

    // Crear notificación dirigida al área destino
    const nuevaNotif = {
      id: Date.now(),
      uidCaso: caso.uid,
      radicado: caso.id,
      paraRol: areaObj.id === 'Coordinación Misional' || areaObj.id === 'FPI' ? 'COORDINADOR' : 'AREA',
      paraArea: areaObj.id,
      bandejaDestino: areaObj.bandeja,
      titulo: `Nuevo caso asignado (${caso.id})`,
      mensaje: `${usuarioActual.nombre} te asignó: "${caso.asunto.slice(0, 55)}..."`,
      fecha: new Date().toLocaleTimeString('es-CO', { hour: '2-digit', minute: '2-digit' }),
      leida: false,
    };
    setNotificaciones((prev) => [nuevaNotif, ...prev]);
    notificarToast(`Asignado a ${areaObj.id} (Notificación enviada)`);
  };

  const generarOficioSENA = (caso, tipoForzado = 'AUTO') => {
    if (!caso) return '';
    const hoyTexto = new Date().toLocaleDateString('es-CO', { day: 'numeric', month: 'long', year: 'numeric' });
    const asuntoMayus = caso.asunto.toUpperCase();
    const peticionario = caso.remitente || 'Aprendiz / Ciudadano(a)';

    let tipo = tipoForzado;
    if (tipo === 'AUTO') {
      if (asuntoMayus.includes('RETIRO')) tipo = 'RETIRO';
      else if (asuntoMayus.includes('APLAZAMIENTO')) tipo = 'APLAZAMIENTO';
      else if (asuntoMayus.includes('QUEJA')) tipo = 'QUEJA';
      else tipo = 'GENERAL';
    }

    const encabezado =
      `549537-4\nSan José de Cúcuta, ${hoyTexto}\n\n` +
      `Señor(a) / Aprendiz\n${peticionario}\n${caso.correoPeticionario || ''}\n\n` +
      `Asunto: Respuesta a comunicación No. ${caso.id}\n\n` +
      `Cordial saludo,\n\n` +
      `El Servicio Nacional de Aprendizaje – SENA trabaja día a día para ser una Entidad ágil y dinámica, orientando sus servicios al beneficio de los ciudadanos.\n\n`;

    const pieFirma =
      `\nManifestamos que nuestro compromiso es atender con oportunidad y eficacia la petición que nos presenta.\n\n` +
      `Cordialmente,\n\nSandra Milena Andrade Jaimes\nCoordinadora de Formación Profesional Integral, Gestión Educativa y Relaciones Corporativas\nCentro de la Industria, la Empresa y los Servicios – Regional Norte de Santander\n` +
      `Proyectó: ${usuarioActual?.nombre || 'Encargado'}`;

    let cuerpo = `En atención a su comunicación recibida con radicado No. ${caso.id}, nos permitimos informarle que [REDACTAR AQUÍ LA RESPUESTA DE FONDO].\n`;
    if (tipo === 'RETIRO') {
      cuerpo =
        `Conforme al citado radicado mediante el cual solicita RETIRO VOLUNTARIO, nos permitimos informar que la novedad debe ser registrada directamente en el sistema académico (Rol Aprendiz > Ejecución de la Formación > Gestión de Novedades > Adicionar Novedad > Retiro Voluntario) para su respectiva validación.\n`;
    } else if (tipo === 'APLAZAMIENTO') {
      cuerpo =
        `Conforme al citado radicado mediante el cual solicita APLAZAMIENTO DE LA FORMACIÓN, nos permitimos informarle que su solicitud ha sido revisada por la Coordinación Académica y se procede según los soportes adjuntos.\n`;
    } else if (tipo === 'QUEJA') {
      cuerpo =
        `Atendiendo su comunicación con radicado No. ${caso.id}, agradecemos su reporte y le informamos que se han iniciado las acciones de seguimiento correspondientes con el área responsable.\n`;
    }

    return encabezado + cuerpo + pieFirma;
  };

  const actual = registros.find((r) => r.uid === uidSeleccionado) || null;

  useEffect(() => {
    if (actual) {
      setPlantillaSeleccionada('AUTO');
      setVistaPreviaOficio(false);
      setBorradorEditable(actual.respuestaRedactada ? actual.respuestaRedactada : generarOficioSENA(actual, 'AUTO'));
    }
  }, [uidSeleccionado]);

  const actualizarCampoPorUid = (uidCaso, campo, valor) => {
    setRegistros((prev) => prev.map((f) => (f.uid === uidCaso ? { ...f, [campo]: valor } : f)));
  };

  const guardarRespuesta = (caso) => {
    const texto = borradorEditable.trim();
    if (!texto) return;
    const ahora = new Date().toLocaleDateString('es-CO');
    const esSubcoord = usuarioActual.rol === 'AREA';
    const nuevoEstado = esSubcoord ? 'Respuesta en Revisión' : 'Respondido';

    setRegistros((prev) =>
      prev.map((f) =>
        f.uid === caso.uid
          ? {
              ...f,
              respuestaRedactada: texto,
              estado: nuevoEstado,
              remitidoPorArea: esSubcoord ? usuarioActual.nombre : f.remitidoPorArea,
              historial: [
                `${ahora} — ${esSubcoord ? `Respuesta proyectada y devuelta a Coordinación por ${usuarioActual.nombre}` : `Respuesta aprobada y cerrada por ${usuarioActual.nombre}`}`,
                ...(f.historial || []),
              ],
            }
          : f
      )
    );

    if (esSubcoord) {
      // Enviar notificación directa a Coordinación Misional / FPI
      const notifRespuesta = {
        id: Date.now(),
        uidCaso: caso.uid,
        radicado: caso.id,
        paraRol: 'COORDINADOR',
        paraArea: 'TODAS',
        bandejaDestino: esCasoFPI(caso) ? 'FPI' : 'MISIONAL',
        titulo: `📩 Respuesta lista (${usuarioActual.area})`,
        mensaje: `${usuarioActual.nombre} envió la proyección para el radicado ${caso.id}.`,
        fecha: new Date().toLocaleTimeString('es-CO', { hour: '2-digit', minute: '2-digit' }),
        leida: false,
      };
      setNotificaciones((prev) => [notifRespuesta, ...prev]);
      notificarToast('¡Respuesta enviada a Coordinación con notificación!');
    } else {
      notificarToast('Respuesta aprobada y caso marcado como Respondido');
    }
  };

  const abrirDesdeNotificacion = (notif) => {
    setNotificaciones((prev) => prev.map((n) => (n.id === notif.id ? { ...n, leida: true } : n)));
    setUidSeleccionado(notif.uidCaso);
    if (usuarioActual.rol === 'AREA') {
      setVistaActiva('Comunicaciones Asignadas');
    } else {
      setVistaActiva(notif.bandejaDestino === 'FPI' ? 'Comunicaciones FPI' : 'Coordinación Misional');
    }
    setPanelNotifsAbierto(false);
  };

  const descargarPDFOficial = (caso) => {
    const doc = new jsPDF({ unit: 'mm', format: 'letter' });
    const margenIzq = 22;
    let y = 20;

    doc.setFillColor(57, 169, 0);
    doc.rect(margenIzq, 12, 12, 12, 'F');
    doc.setFillColor(255, 108, 0);
    doc.circle(margenIzq + 6, 15, 2, 'F');
    doc.setTextColor(255, 255, 255);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(12);
    doc.text('S', margenIzq + 4.3, 21.5);

    doc.setTextColor(0, 50, 77);
    doc.setFontSize(10);
    doc.text('SERVICIO NACIONAL DE APRENDIZAJE - SENA', margenIzq + 16, 16.5);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8.5);
    doc.text('Regional Norte de Santander — Centro de la Industria, la Empresa y los Servicios (CIES)', margenIzq + 16, 21.5);

    y = 33;
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(10);
    doc.setTextColor(20, 20, 20);

    const lineas = doc.splitTextToSize(borradorEditable, 170);
    lineas.forEach((linea) => {
      if (y > 250) { doc.addPage(); y = 20; }
      if (linea.includes('Sandra Milena Andrade Jaimes') && incluirFirmaCoord) {
        y += 4;
        doc.setFont('times', 'italic');
        doc.setFontSize(14);
        doc.setTextColor(0, 50, 77);
        doc.text('Sandra Andrade Jaimes', margenIzq + 2, y - 1);
        y += 5;
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(10);
        doc.setTextColor(20, 20, 20);
      }
      doc.text(linea, margenIzq, y);
      y += 5.2;
    });

    doc.save(`Oficio_SENA_${caso.id}.pdf`);
    notificarToast(`PDF Oficio_SENA_${caso.id}.pdf descargado`);
  };

  // =========================================================================
  // PANTALLA DE LOGIN
  // =========================================================================
  if (!usuarioActual) {
    return (
      <div className="min-h-screen bg-[#00324D] flex items-center justify-center p-4">
        <div className="bg-white rounded-2xl shadow-xl max-w-md w-full p-8 space-y-6 border-t-4 border-[#39A900]">
          <div className="text-center flex flex-col items-center">
            <LogoSENA size={56} />
            <h1 className="text-xl font-bold text-[#00324D] mt-3">SENA — Gestión Misional y FPI</h1>
            <p className="text-xs text-slate-500 mt-1">Regional Norte de Santander — Piloto Institucional</p>
          </div>

          <form onSubmit={manejarLogin} className="space-y-4">
            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1">Usuario</label>
              <input
                type="text"
                value={inputUsuario}
                onChange={(e) => setInputUsuario(e.target.value)}
                placeholder="Ej: misional.fpi"
                className="w-full text-sm border border-slate-300 rounded-xl px-3.5 py-2.5 focus:outline-none focus:border-[#39A900]"
              />
            </div>
            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1">Contraseña</label>
              <input
                type="password"
                value={inputClave}
                onChange={(e) => setInputClave(e.target.value)}
                placeholder="••••••"
                className="w-full text-sm border border-slate-300 rounded-xl px-3.5 py-2.5 focus:outline-none focus:border-[#39A900]"
              />
            </div>
            {errorLogin && <p className="text-xs text-red-600 font-semibold">{errorLogin}</p>}
            <button type="submit" className="w-full bg-[#39A900] hover:bg-[#007832] text-white font-bold text-sm py-3 rounded-xl transition">
              Ingresar al Sistema →
            </button>
          </form>

          <div className="pt-4 border-t border-slate-100">
            <p className="text-[11px] font-bold text-slate-400 uppercase text-center mb-2.5">Perfiles Disponibles (Clave: 123)</p>
            <div className="grid grid-cols-2 gap-2">
              {usuarios.map((u) => (
                <button
                  key={u.id}
                  type="button"
                  onClick={() => { setInputUsuario(u.usuario); setInputClave(u.clave); }}
                  className="text-left p-2.5 rounded-lg border border-slate-200 hover:border-[#39A900] hover:bg-[#39A900]/5 transition"
                >
                  <p className="text-xs font-bold text-[#00324D] truncate">{u.nombre}</p>
                  <p className="text-[10px] text-slate-500">{u.rol === 'AREA' ? `Área: ${u.area}` : u.rol}</p>
                </button>
              ))}
            </div>
          </div>
        </div>
      </div>
    );
  }

  // =========================================================================
  // NOTIFICACIONES VISIBLES PARA EL USUARIO ACTUAL
  // =========================================================================
  const notifsUsuario = notificaciones.filter((n) => {
    if (usuarioActual.rol === 'AREA') {
      return n.paraRol === 'AREA' && n.paraArea.toLowerCase() === usuarioActual.area.toLowerCase();
    }
    return n.paraRol === 'COORDINADOR';
  });
  const sinLeer = notifsUsuario.filter((n) => !n.leida).length;

  // =========================================================================
  // SEPARACIÓN ESTRICTA DE BANDEJAS Y MÉTRICAS
  // =========================================================================
  const registrosVisibles =
    usuarioActual.rol === 'AREA'
      ? registros.filter((r) => r.responsable.toLowerCase() === usuarioActual.area.toLowerCase())
      : registros;

  const registrosFPI = registrosVisibles.filter((r) => esCasoFPI(r));
  const registrosMisional = registrosVisibles.filter((r) => !esCasoFPI(r));

  const enGestion = registrosVisibles.filter((r) => r.estado !== 'Respondido' && r.estado !== 'Archivado');
  const enRevision = registrosVisibles.filter((r) => r.estado === 'Respuesta en Revisión');
  const respondidas = registrosVisibles.filter((r) => r.estado === 'Respondido');
  const vencidas = enGestion.filter((r) => calcularDiasRestantes(r.fechaPromesa) < 0);
  const urgentes = enGestion.filter((r) => {
    const d = calcularDiasRestantes(r.fechaPromesa);
    return d >= 0 && d <= 3;
  });

  const mapaResponsables = registrosVisibles.reduce((acc, item) => {
    const resp = item.personaEncargada || item.responsable || 'Sin asignar';
    if (!acc[resp]) acc[resp] = { total: 0, activos: 0 };
    acc[resp].total += 1;
    if (item.estado !== 'Respondido' && item.estado !== 'Archivado') acc[resp].activos += 1;
    return acc;
  }, {});
  const listaResponsables = Object.entries(mapaResponsables);

  const coloresTipo = {
    'PQR': '#FF6C00',
    'D. Petición': '#00324D',
    'Tutela': '#DC2626',
    'Oficio': '#39A900',
    'Correo Inst.': '#007832',
  };
  const conteoTipos = registrosVisibles.reduce((acc, r) => {
    acc[r.tipo] = (acc[r.tipo] || 0) + 1;
    return acc;
  }, {});
  const totalTipos = registrosVisibles.length || 1;
  let acumuladoPorcentaje = 0;
  const segmentosPastel = Object.entries(conteoTipos).map(([tipo, cant]) => {
    const pct = (cant / totalTipos) * 100;
    const inicio = acumuladoPorcentaje;
    acumuladoPorcentaje += pct;
    return { tipo, cant, pct, inicio, color: coloresTipo[tipo] || '#64748B' };
  });

  const estadosOrdenados = [
    { nombre: 'Pendiente', cantidad: registrosVisibles.filter((r) => r.estado === 'Pendiente').length, color: 'bg-[#00324D]' },
    { nombre: 'En Trámite', cantidad: registrosVisibles.filter((r) => r.estado === 'En Trámite').length, color: 'bg-[#FF6C00]' },
    { nombre: 'En Revisión', cantidad: enRevision.length, color: 'bg-emerald-500' },
    { nombre: 'Respondido', cantidad: respondidas.length, color: 'bg-[#39A900]' },
    { nombre: 'Vencido', cantidad: vencidas.length, color: 'bg-red-600' },
  ];
  const maxEstado = Math.max(...estadosOrdenados.map((e) => e.cantidad), 1);

  const hoyFormateado = new Date().toLocaleDateString('es-CO', { day: 'numeric', month: 'short', year: 'numeric' });

  const menuLateral =
    usuarioActual.rol === 'AREA'
      ? [{ nombre: 'Comunicaciones Asignadas', icono: '✉', badge: registrosVisibles.length }]
      : [
          { nombre: 'Panel General', icono: '⊞', badge: null },
          { nombre: 'Coordinación Misional', icono: '🏛️', badge: registrosMisional.length },
          { nombre: 'Comunicaciones FPI', icono: '🎓', badge: registrosFPI.length },
          ...(usuarioActual.rol === 'ADMIN' ? [{ nombre: 'Configuración', icono: '⚙', badge: null }] : []),
        ];

  const cambiarVista = (nombreVista) => {
    setVistaActiva(nombreVista);
    setFiltroRapido('TODOS');
    if (nombreVista === 'Coordinación Misional' && registrosMisional.length > 0) {
      setUidSeleccionado(registrosMisional[0].uid);
    } else if (nombreVista === 'Comunicaciones FPI') {
      setUidSeleccionado(registrosFPI.length > 0 ? registrosFPI[0].uid : '');
    }
  };

  let baseBandeja = registrosVisibles;
  if (vistaActiva === 'Coordinación Misional') baseBandeja = registrosMisional;
  else if (vistaActiva === 'Comunicaciones FPI') baseBandeja = registrosFPI;

  let registrosFiltrados = baseBandeja.filter((r) => {
    if (filtroRapido === 'URGENTES' && (r.estado === 'Respondido' || calcularDiasRestantes(r.fechaPromesa) > 3)) return false;
    if (filtroRapido === 'REVISION' && r.estado !== 'Respuesta en Revisión') return false;
    if (busqueda.trim() !== '') {
      const q = busqueda.toLowerCase();
      return r.asunto.toLowerCase().includes(q) || r.id.toLowerCase().includes(q) || r.remitente.toLowerCase().includes(q);
    }
    return true;
  });

  if (filtroRapido === 'URGENTES') {
    registrosFiltrados = [...registrosFiltrados].sort(
      (a, b) => calcularDiasRestantes(a.fechaPromesa) - calcularDiasRestantes(b.fechaPromesa)
    );
  }

  const palabrasRespuesta = borradorEditable.trim() ? borradorEditable.trim().split(/\s+/).length : 0;

  return (
    <div className="flex min-h-screen bg-[#F4F6F9] text-slate-800 font-sans">
      {mensajeToast && (
        <div className="fixed bottom-5 right-5 z-50 bg-[#00324D] text-white text-xs font-bold px-4 py-3 rounded-xl shadow-lg border-l-4 border-[#39A900]">
          {mensajeToast}
        </div>
      )}

      {/* BARRA LATERAL INSTITUCIONAL */}
      <aside className="w-64 bg-[#00324D] text-slate-200 flex flex-col justify-between shrink-0">
        <div>
          <div className="p-5 flex items-center gap-3 border-b border-white/10">
            <div className="bg-white p-1.5 rounded-xl shadow-xs shrink-0">
              <LogoSENA size={32} />
            </div>
            <div>
              <h2 className="text-white font-bold text-sm leading-tight">SENA Regional</h2>
              <p className="text-[11px] text-[#39A900] font-semibold">Norte de Santander</p>
            </div>
          </div>

          <nav className="p-3 space-y-1.5 mt-2">
            {menuLateral.map((item) => {
              const activo = vistaActiva === item.nombre;
              return (
                <button
                  key={item.nombre}
                  onClick={() => cambiarVista(item.nombre)}
                  className={`w-full flex items-center justify-between px-3.5 py-2.5 rounded-xl text-xs font-semibold transition ${
                    activo ? 'bg-[#39A900] text-white shadow-xs' : 'text-slate-200 hover:bg-white/10'
                  }`}
                >
                  <span className="flex items-center gap-2.5">
                    <span>{item.icono}</span>
                    <span>{item.nombre}</span>
                  </span>
                  {item.badge !== null && (
                    <span className={`${activo ? 'bg-white text-[#007832]' : 'bg-[#FF6C00] text-white'} text-[10px] font-bold px-2 py-0.5 rounded-full`}>
                      {item.badge}
                    </span>
                  )}
                </button>
              );
            })}
          </nav>
        </div>

        <div className="p-4 border-t border-white/10 space-y-3">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-full bg-[#39A900] flex items-center justify-center text-xs text-white font-bold shrink-0">
              {usuarioActual.nombre.slice(0, 2).toUpperCase()}
            </div>
            <div className="min-w-0">
              <p className="text-xs font-bold text-white truncate">{usuarioActual.nombre}</p>
              <p className="text-[10px] text-slate-300 truncate">{usuarioActual.rol === 'AREA' ? `Área: ${usuarioActual.area}` : usuarioActual.rol}</p>
            </div>
          </div>
          <button
            onClick={cerrarSesion}
            className="w-full text-xs bg-white/10 hover:bg-[#FF6C00] text-white font-semibold py-2 rounded-lg transition"
          >
            Cambiar de Perfil / Salir
          </button>
        </div>
      </aside>

      {/* ZONA PRINCIPAL */}
      <div className="flex-1 flex flex-col min-w-0">
        <header className="bg-white border-b border-slate-200 px-6 py-3 flex flex-wrap justify-between items-center gap-3 relative">
          <div className="flex items-center gap-3">
            <LogoSENA size={28} />
            <div>
              <h1 className="text-base font-bold text-[#00324D]">{vistaActiva}</h1>
              <p className="text-[11px] text-slate-500">Centro de la Industria, la Empresa y los Servicios — CIES</p>
            </div>
          </div>

          <div className="flex items-center gap-2.5">
            {/* CAMPANA DE NOTIFICACIONES EN TIEMPO REAL */}
            <div className="relative">
              <button
                onClick={() => setPanelNotifsAbierto(!panelNotifsAbierto)}
                className="relative p-2 rounded-lg border border-slate-200 hover:border-[#39A900] bg-slate-50 text-[#00324D] transition"
                title="Notificaciones de asignaciones y respuestas"
              >
                <span className="text-sm">🔔</span>
                {sinLeer > 0 && (
                  <span className="absolute -top-1.5 -right-1.5 bg-[#FF6C00] text-white text-[10px] font-extrabold w-5 h-5 rounded-full flex items-center justify-center shadow-xs">
                    {sinLeer}
                  </span>
                )}
              </button>

              {panelNotifsAbierto && (
                <div className="absolute right-0 mt-2 w-80 bg-white rounded-xl shadow-xl border border-slate-200 z-50 overflow-hidden">
                  <div className="bg-[#00324D] text-white px-4 py-2.5 flex justify-between items-center">
                    <span className="text-xs font-bold">Notificaciones ({notifsUsuario.length})</span>
                    {notifsUsuario.length > 0 && (
                      <button
                        onClick={() =>
                          setNotificaciones((prev) =>
                            prev.map((n) => (notifsUsuario.some((u) => u.id === n.id) ? { ...n, leida: true } : n))
                          )
                        }
                        className="text-[10px] text-[#39A900] font-bold hover:underline"
                      >
                        Marcar leídas
                      </button>
                    )}
                  </div>
                  <div className="max-h-72 overflow-y-auto divide-y divide-slate-100">
                    {notifsUsuario.length === 0 ? (
                      <p className="text-xs text-slate-400 text-center py-6">Sin notificaciones nuevas.</p>
                    ) : (
                      notifsUsuario.map((n) => (
                        <div
                          key={n.id}
                          onClick={() => abrirDesdeNotificacion(n)}
                          className={`p-3 cursor-pointer hover:bg-slate-50 transition ${!n.leida ? 'bg-[#39A900]/5' : ''}`}
                        >
                          <div className="flex justify-between items-center text-[10px] mb-0.5">
                            <span className="font-bold text-[#00324D]">{n.titulo}</span>
                            <span className="text-slate-400">{n.fecha}</span>
                          </div>
                          <p className="text-[11px] text-slate-600 leading-snug">{n.mensaje}</p>
                        </div>
                      ))
                    )}
                  </div>
                </div>
              )}
            </div>

            {usuarioActual.rol !== 'AREA' && (
              <>
                <label className="cursor-pointer bg-[#39A900] hover:bg-[#007832] text-white text-xs font-semibold px-3.5 py-1.5 rounded-lg transition">
                  📂 Cargar Excel
                  <input type="file" accept=".xlsx, .xls, .csv" onChange={manejarCargaExcel} className="hidden" />
                </label>
                <button onClick={exportarExcelActualizado} className="bg-white hover:bg-slate-50 text-[#00324D] border border-slate-300 text-xs font-semibold px-3 py-1.5 rounded-lg transition">
                  💾 Exportar Excel
                </button>
              </>
            )}
            <span className="text-xs text-[#00324D] bg-slate-100 px-3 py-1.5 rounded-lg font-semibold">{hoyFormateado}</span>
          </div>
        </header>

        {/* BANNER DE AVISO CUANDO HAY RESPUESTAS DEVUELTAS POR SUBCOORDINACIONES */}
        {usuarioActual.rol !== 'AREA' && enRevision.length > 0 && (
          <div className="bg-emerald-600 text-white px-6 py-2 text-xs font-bold flex justify-between items-center">
            <span>📩 Tienes {enRevision.length} respuesta(s) proyectada(s) por las áreas lista(s) para revisión y firma</span>
            <button
              onClick={() => {
                const primerCaso = enRevision[0];
                setUidSeleccionado(primerCaso.uid);
                setVistaActiva(esCasoFPI(primerCaso) ? 'Comunicaciones FPI' : 'Coordinación Misional');
                setFiltroRapido('REVISION');
              }}
              className="underline"
            >
              Ver respuestas listas ›
            </button>
          </div>
        )}

        <main className="p-6 space-y-6 max-w-[1400px] w-full mx-auto">
          {vistaActiva === 'Configuración' && usuarioActual.rol === 'ADMIN' ? (
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
              <div className="lg:col-span-8 bg-white p-6 rounded-xl border border-slate-200 space-y-4">
                <h2 className="text-sm font-bold text-[#00324D]">Gestión de Perfiles y Roles</h2>
                <form onSubmit={crearUsuario} className="bg-slate-50 p-4 rounded-xl border border-slate-200 space-y-3">
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <input type="text" value={nuevoNombre} onChange={(e) => setNuevoNombre(e.target.value)} placeholder="Nombre / Cargo" className="text-xs border border-slate-300 rounded-lg p-2 bg-white" />
                    <input type="text" value={nuevoUser} onChange={(e) => setNuevoUser(e.target.value)} placeholder="Usuario de acceso" className="text-xs border border-slate-300 rounded-lg p-2 bg-white" />
                    <select value={nuevoRol} onChange={(e) => setNuevoRol(e.target.value)} className="text-xs border border-slate-300 rounded-lg p-2 bg-white">
                      <option value="AREA">Subcoordinación (Vista operativa)</option>
                      <option value="COORDINADOR">Coordinación Misional / FPI</option>
                      <option value="ADMIN">Administrador</option>
                    </select>
                    {nuevoRol === 'AREA' && (
                      <select value={nuevaArea} onChange={(e) => setNuevaArea(e.target.value)} className="text-xs border border-slate-300 rounded-lg p-2 bg-white">
                        <option value="Articula">Articula</option>
                        <option value="SGVA">SGVA</option>
                        <option value="Industria">Industria</option>
                        <option value="MTT">MTT</option>
                        <option value="SOVA">SOVA</option>
                      </select>
                    )}
                  </div>
                  <button type="submit" className="bg-[#39A900] hover:bg-[#007832] text-white text-xs font-bold px-4 py-2 rounded-lg">+ Crear Perfil (Clave: 123)</button>
                </form>

                <table className="w-full text-left text-xs">
                  <thead className="bg-slate-50 border-b">
                    <tr><th className="p-2">Nombre</th><th className="p-2">Usuario</th><th className="p-2">Rol / Área</th><th className="p-2"></th></tr>
                  </thead>
                  <tbody className="divide-y">
                    {usuarios.map((u) => (
                      <tr key={u.id}>
                        <td className="p-2 font-semibold">{u.nombre}</td>
                        <td className="p-2 text-slate-500">{u.usuario}</td>
                        <td className="p-2">{u.rol === 'AREA' ? `Área: ${u.area}` : u.rol}</td>
                        <td className="p-2 text-right">{u.id !== 1 && <button onClick={() => eliminarUsuario(u.id)} className="text-red-500 font-semibold">Quitar</button>}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              <div className="lg:col-span-4 bg-white p-6 rounded-xl border border-slate-200 space-y-3 h-fit">
                <h2 className="text-sm font-bold text-[#00324D]">Reiniciar Piloto</h2>
                <p className="text-xs text-slate-500">Restaura los registros de muestra originales y limpia notificaciones.</p>
                <button onClick={restaurarPiloto} className="w-full bg-red-50 hover:bg-red-100 text-red-700 text-xs font-bold py-2.5 rounded-lg transition">
                  Restaurar Datos Iniciales
                </button>
              </div>
            </div>
          ) : vistaActiva === 'Panel General' ? (
            <>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-5">
                <div className="bg-white p-5 rounded-xl border-t-4 border-[#00324D] shadow-2xs">
                  <div className="text-3xl font-extrabold text-[#00324D]">{enGestion.length}</div>
                  <div className="text-xs font-bold text-slate-700 mt-1">En Gestión Total</div>
                  <div className="text-[11px] text-slate-400">Misional ({registrosMisional.length}) • FPI ({registrosFPI.length})</div>
                </div>

                <div className="bg-white p-5 rounded-xl border-t-4 border-emerald-500 shadow-2xs">
                  <div className="text-3xl font-extrabold text-emerald-600">{enRevision.length}</div>
                  <div className="text-xs font-bold text-slate-700 mt-1">Listos para Firma</div>
                  <div className="text-[11px] text-slate-400">Respuestas devueltas por áreas</div>
                </div>

                <div className="bg-white p-5 rounded-xl border-t-4 border-[#FF6C00] shadow-2xs">
                  <div className="text-3xl font-extrabold text-[#FF6C00]">{urgentes.length + vencidas.length}</div>
                  <div className="text-xs font-bold text-slate-700 mt-1">Prioritarios / Vencidos</div>
                  <div className="text-[11px] text-slate-400">Vencen en ≤ 3 días</div>
                </div>

                <div className="bg-white p-5 rounded-xl border-t-4 border-[#39A900] shadow-2xs">
                  <div className="text-3xl font-extrabold text-[#39A900]">{respondidas.length}</div>
                  <div className="text-xs font-bold text-slate-700 mt-1">Respondidas</div>
                  <div className="text-[11px] text-slate-400">Cerradas satisfactoriamente</div>
                </div>
              </div>

              <div className="grid grid-cols-1 lg:grid-cols-12 gap-5">
                <div className="lg:col-span-8 bg-white p-5 rounded-xl border border-slate-200/80">
                  <div className="flex justify-between items-center mb-4">
                    <h3 className="text-xs font-bold text-[#00324D] flex items-center gap-2">
                      <span className="w-2.5 h-2.5 rounded-full bg-[#FF6C00]"></span>
                      Comunicaciones en Curso
                    </h3>
                    <div className="flex gap-3">
                      <button onClick={() => cambiarVista('Coordinación Misional')} className="text-xs text-[#00324D] font-bold hover:underline">
                        Ir a Misional ›
                      </button>
                      <button onClick={() => cambiarVista('Comunicaciones FPI')} className="text-xs text-[#39A900] font-bold hover:underline">
                        Ir a FPI ›
                      </button>
                    </div>
                  </div>

                  <div className="space-y-3">
                    {enGestion.slice(0, 4).map((item) => {
                      const riesgo = obtenerDiagnosticoRiesgo(item);
                      const esDeFPI = esCasoFPI(item);
                      return (
                        <div
                          key={item.uid}
                          onClick={() => {
                            setUidSeleccionado(item.uid);
                            setVistaActiva(esDeFPI ? 'Comunicaciones FPI' : 'Coordinación Misional');
                          }}
                          className="p-3.5 rounded-xl border border-slate-200 hover:border-[#39A900] bg-slate-50/50 cursor-pointer flex justify-between items-center gap-3 transition"
                        >
                          <div className="flex items-center gap-3 min-w-0">
                            <span className={`px-2.5 py-1 rounded-md text-[10px] font-bold shrink-0 ${esDeFPI ? 'bg-[#39A900]/15 text-[#007832]' : 'bg-[#00324D]/10 text-[#00324D]'}`}>
                              {esDeFPI ? 'FPI' : 'MISIONAL'}
                            </span>
                            <div className="min-w-0">
                              <p className="text-xs font-bold text-slate-800 truncate">{item.asunto}</p>
                              <p className="text-[11px] text-slate-500 mt-0.5">{item.id} • {item.remitente}</p>
                            </div>
                          </div>
                          <div className="text-right shrink-0">
                            <span className={`text-[11px] font-bold px-2 py-0.5 rounded ${riesgo.color}`}>{riesgo.etiqueta}</span>
                            <p className="text-[11px] text-slate-400 mt-1">{item.responsable}</p>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>

                <div className="lg:col-span-4 bg-white p-5 rounded-xl border border-slate-200/80">
                  <h3 className="text-xs font-bold text-[#00324D] mb-4">Carga por Responsable</h3>
                  <div className="space-y-3.5">
                    {listaResponsables.map(([nombre, info]) => {
                      const pct = Math.round((info.activos / info.total) * 100);
                      const colorBarra = pct >= 90 ? 'bg-red-600' : pct >= 50 ? 'bg-[#FF6C00]' : 'bg-[#39A900]';
                      return (
                        <div key={nombre}>
                          <div className="flex justify-between text-xs mb-1">
                            <span className="font-semibold text-slate-700">{nombre}</span>
                            <span className="text-slate-400 font-medium">{info.activos}/{info.total}</span>
                          </div>
                          <div className="w-full h-2 bg-slate-100 rounded-full overflow-hidden">
                            <div className={`h-full rounded-full ${colorBarra}`} style={{ width: `${pct}%` }} />
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>
              </div>

              <div className="grid grid-cols-1 lg:grid-cols-12 gap-5">
                <div className="lg:col-span-6 bg-white p-5 rounded-xl border border-slate-200/80">
                  <h3 className="text-xs font-bold text-[#00324D] mb-4">Distribución por Tipo</h3>
                  <div className="flex flex-wrap items-center justify-center gap-6 py-2">
                    <svg viewBox="0 0 36 36" className="w-36 h-36 -rotate-90">
                      {segmentosPastel.map((seg) => (
                        <circle
                          key={seg.tipo}
                          cx="18"
                          cy="18"
                          r="14"
                          fill="transparent"
                          stroke={seg.color}
                          strokeWidth="8"
                          strokeDasharray={`${(seg.pct * 87.96) / 100} 87.96`}
                          strokeDashoffset={`-${(seg.inicio * 87.96) / 100}`}
                        />
                      ))}
                    </svg>
                    <div className="space-y-1.5 text-xs">
                      {segmentosPastel.map((seg) => (
                        <div key={seg.tipo} className="flex items-center gap-2">
                          <span className="w-2.5 h-2.5 rounded-full" style={{ backgroundColor: seg.color }}></span>
                          <span className="font-semibold text-slate-700">{seg.tipo}:</span>
                          <span className="text-slate-500 font-bold">{seg.cant}</span>
                        </div>
                      ))}
                    </div>
                  </div>
                </div>

                <div className="lg:col-span-6 bg-white p-5 rounded-xl border border-slate-200/80 flex flex-col justify-between">
                  <h3 className="text-xs font-bold text-[#00324D] mb-4">Distribución por Estado</h3>
                  <div className="h-40 flex items-end justify-around gap-3 pt-4 px-4 border-b border-slate-100">
                    {estadosOrdenados.map((est) => {
                      const alturaPct = Math.max(8, Math.round((est.cantidad / maxEstado) * 100));
                      return (
                        <div key={est.nombre} className="flex flex-col items-center gap-1.5 flex-1 h-full justify-end">
                          <span className="text-[11px] font-bold text-slate-600">{est.cantidad}</span>
                          <div className={`w-7 rounded-t-md transition-all ${est.color}`} style={{ height: `${alturaPct}%` }} />
                        </div>
                      );
                    })}
                  </div>
                  <div className="flex justify-around gap-3 pt-2 px-4 text-[10px] font-semibold text-slate-500 text-center">
                    {estadosOrdenados.map((est) => (
                      <span key={est.nombre} className="flex-1 truncate">{est.nombre}</span>
                    ))}
                  </div>
                </div>
              </div>
            </>
          ) : (
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-5">
              {/* LISTA IZQUIERDA */}
              <div className="lg:col-span-4 bg-white rounded-xl border border-slate-200 overflow-hidden flex flex-col">
                <div className="p-3 border-b bg-slate-50 space-y-2">
                  <input
                    type="text"
                    value={busqueda}
                    onChange={(e) => setBusqueda(e.target.value)}
                    placeholder="Buscar radicado, remitente o asunto..."
                    className="w-full text-xs border border-slate-200 rounded-lg px-3 py-2 bg-white focus:outline-none focus:border-[#39A900]"
                  />
                  <div className="flex gap-1.5">
                    <button
                      onClick={() => setFiltroRapido(filtroRapido === 'URGENTES' ? 'TODOS' : 'URGENTES')}
                      className={`flex-1 text-[11px] font-bold py-1.5 px-2 rounded-lg transition ${
                        filtroRapido === 'URGENTES'
                          ? 'bg-[#FF6C00] text-white'
                          : 'bg-white border border-slate-200 text-[#00324D] hover:border-[#FF6C00]'
                      }`}
                    >
                      ⚡ Urgentes
                    </button>
                    {usuarioActual.rol !== 'AREA' && (
                      <button
                        onClick={() => setFiltroRapido(filtroRapido === 'REVISION' ? 'TODOS' : 'REVISION')}
                        className={`flex-1 text-[11px] font-bold py-1.5 px-2 rounded-lg transition ${
                          filtroRapido === 'REVISION'
                            ? 'bg-emerald-600 text-white'
                            : 'bg-white border border-slate-200 text-emerald-700 hover:border-emerald-500'
                        }`}
                      >
                        📩 Listos Firma ({enRevision.length})
                      </button>
                    )}
                  </div>
                </div>

                <div className="divide-y divide-slate-100 overflow-y-auto max-h-[650px]">
                  {registrosFiltrados.map((fila) => {
                    const seleccionado = uidSeleccionado === fila.uid;
                    const riesgo = obtenerDiagnosticoRiesgo(fila);
                    return (
                      <div
                        key={fila.uid}
                        onClick={() => setUidSeleccionado(fila.uid)}
                        className={`p-3.5 cursor-pointer transition border-l-4 ${
                          seleccionado ? 'bg-[#39A900]/10 border-l-[#39A900]' : 'hover:bg-slate-50 border-l-transparent'
                        }`}
                      >
                        <div className="flex justify-between items-center text-[10px] mb-1">
                          <span className="font-bold px-2 py-0.5 rounded bg-[#00324D]/10 text-[#00324D]">{fila.tipo}</span>
                          <span className={`font-bold px-1.5 py-0.5 rounded ${riesgo.color}`}>{riesgo.etiqueta}</span>
                        </div>
                        <p className="text-xs font-bold text-slate-800 line-clamp-2">{fila.asunto}</p>
                        <div className="flex justify-between items-center mt-1.5 text-[11px] text-slate-500">
                          <span className="truncate max-w-[160px]">{fila.remitente}</span>
                          <span className="font-semibold text-[#007832]">{fila.responsable}</span>
                        </div>
                      </div>
                    );
                  })}
                  {registrosFiltrados.length === 0 && (
                    <p className="text-xs text-slate-400 text-center py-10">No hay registros con los filtros actuales.</p>
                  )}
                </div>
              </div>

              {/* DETALLE DERECHO */}
              <div className="lg:col-span-8 bg-white rounded-xl border border-slate-200 p-5 space-y-5">
                {actual && registrosFiltrados.some((r) => r.uid === actual.uid) ? (
                  <>
                    <div className="border border-slate-200 rounded-xl p-4 bg-slate-50/70 space-y-2.5">
                      <div className="flex flex-wrap justify-between items-center gap-2">
                        <div className="flex items-center gap-2">
                          <span className="text-xs font-extrabold text-[#00324D] bg-white px-2.5 py-1 rounded-md border border-slate-200">
                            Radicado: {actual.id}
                          </span>
                          <span className="text-[11px] font-bold px-2.5 py-1 rounded-md bg-[#39A900]/15 text-[#007832]">
                            {esCasoFPI(actual) ? 'Bandeja FPI' : 'Coordinación Misional'}
                          </span>
                        </div>
                        <span className="text-[11px] text-slate-500 font-medium">
                          Recibido: {actual.fechaRecepcion} • Límite: <strong>{actual.fechaPromesa}</strong>
                        </span>
                      </div>

                      <div className={`text-xs font-semibold px-3 py-2 rounded-lg ${obtenerDiagnosticoRiesgo(actual).color}`}>
                        {obtenerDiagnosticoRiesgo(actual).consejo}
                      </div>

                      <p className="text-xs text-slate-600">
                        Solicitante: <strong>{actual.remitente}</strong> {actual.correoPeticionario && `(${actual.correoPeticionario})`}
                      </p>
                      <h3 className="text-sm font-bold text-slate-900">{actual.asunto}</h3>
                      <p className="text-xs text-slate-600 bg-white p-3.5 rounded-lg border border-slate-200 leading-relaxed">
                        {actual.descripcion}
                      </p>
                    </div>

                    {usuarioActual.rol !== 'AREA' && (
                      <div className="bg-slate-50 p-4 rounded-xl border border-slate-200 space-y-3">
                        <div className="flex flex-wrap justify-between items-center gap-2">
                          <span className="text-xs font-bold text-[#00324D]">⚡ Asignación Rápida en 1 Clic</span>
                          <div className="flex items-center gap-2">
                            <span className="text-[11px] text-slate-500">Estado:</span>
                            <select
                              value={actual.estado}
                              onChange={(e) => actualizarCampoPorUid(actual.uid, 'estado', e.target.value)}
                              className="text-xs border border-slate-300 rounded-lg px-2.5 py-1 bg-white font-semibold text-[#00324D]"
                            >
                              <option value="Pendiente">Pendiente</option>
                              <option value="En Trámite">En Trámite</option>
                              <option value="Respuesta en Revisión">Respuesta en Revisión</option>
                              <option value="Respondido">Respondido</option>
                              <option value="Archivado">Archivado</option>
                            </select>
                          </div>
                        </div>

                        <div className="flex flex-wrap gap-2">
                          {AREAS_DESTINO.map((area) => {
                            const esActiva = actual.responsable.toLowerCase() === area.id.toLowerCase();
                            return (
                              <button
                                key={area.id}
                                type="button"
                                onClick={() => asignarAreaEnUnClic(actual, area)}
                                className={`px-3 py-1.5 rounded-full text-xs font-bold transition flex items-center gap-1.5 ${
                                  esActiva
                                    ? 'bg-[#39A900] text-white shadow-xs'
                                    : 'bg-white border border-slate-300 text-slate-700 hover:border-[#39A900] hover:text-[#007832]'
                                }`}
                              >
                                <span>{esActiva ? '✓' : '+'}</span>
                                <span>{area.etiqueta}</span>
                              </button>
                            );
                          })}
                        </div>

                        <div className="flex items-center gap-2 pt-1">
                          <span className="text-[11px] font-semibold text-slate-500">Responsable directo:</span>
                          <input
                            type="text"
                            value={actual.personaEncargada || ''}
                            onChange={(e) => actualizarCampoPorUid(actual.uid, 'personaEncargada', e.target.value)}
                            placeholder="Escribe el nombre del encargado..."
                            className="flex-1 text-xs border border-slate-200 rounded-lg px-3 py-1.5 bg-white focus:outline-none focus:border-[#39A900]"
                          />
                        </div>
                      </div>
                    )}

                    <div className="border border-slate-200 rounded-xl overflow-hidden shadow-2xs">
                      <div className="bg-[#00324D] text-white px-4 py-2.5 flex flex-wrap justify-between items-center gap-2">
                        <div className="flex items-center gap-2">
                          <span className="text-xs font-bold">📝 Estudio de Redacción Oficial (Código 549537-4)</span>
                          <span className="text-[10px] bg-white/15 px-2 py-0.5 rounded">{palabrasRespuesta} palabras</span>
                        </div>

                        <div className="flex items-center gap-2">
                          <select
                            value={plantillaSeleccionada}
                            onChange={(e) => {
                              setPlantillaSeleccionada(e.target.value);
                              setBorradorEditable(generarOficioSENA(actual, e.target.value));
                            }}
                            className="text-xs bg-white text-[#00324D] rounded-lg px-2.5 py-1 font-semibold"
                          >
                            <option value="AUTO">Plantilla Automática</option>
                            <option value="RETIRO">Retiro Voluntario</option>
                            <option value="APLAZAMIENTO">Aplazamiento de Formación</option>
                            <option value="QUEJA">Respuesta a Queja</option>
                            <option value="GENERAL">Respuesta General</option>
                          </select>

                          <button
                            type="button"
                            onClick={() => setVistaPreviaOficio(!vistaPreviaOficio)}
                            className="text-xs bg-[#FF6C00] hover:bg-orange-600 text-white font-bold px-3 py-1 rounded-lg transition"
                          >
                            {vistaPreviaOficio ? '✏️ Volver a Editar' : '👁️ Vista Previa Oficio'}
                          </button>
                        </div>
                      </div>

                      {vistaPreviaOficio ? (
                        <div className="p-6 bg-slate-100">
                          <div className="max-w-2xl mx-auto bg-white p-8 rounded-lg shadow-md border border-slate-200 space-y-5">
                            <div className="flex items-center gap-3 pb-4 border-b-2 border-[#39A900]">
                              <LogoSENA size={40} />
                              <div>
                                <p className="text-xs font-extrabold text-[#00324D]">SERVICIO NACIONAL DE APRENDIZAJE — SENA</p>
                                <p className="text-[11px] text-slate-500">Regional Norte de Santander • Centro de la Industria, la Empresa y los Servicios (CIES)</p>
                              </div>
                            </div>
                            <div className="text-xs text-slate-800 whitespace-pre-line leading-relaxed font-serif">
                              {borradorEditable}
                            </div>
                          </div>
                        </div>
                      ) : (
                        <div className="p-4 bg-white">
                          <textarea
                            rows="12"
                            value={borradorEditable}
                            onChange={(e) => setBorradorEditable(e.target.value)}
                            className="w-full text-xs font-sans text-slate-800 border border-slate-200 rounded-xl p-4 bg-slate-50/40 leading-relaxed focus:outline-none focus:border-[#39A900] focus:bg-white transition"
                          />
                        </div>
                      )}

                      <div className="bg-slate-50 px-4 py-3 border-t border-slate-200 flex flex-wrap justify-between items-center gap-3">
                        {usuarioActual.rol !== 'AREA' ? (
                          <label className="flex items-center gap-2 text-xs text-slate-700 font-medium cursor-pointer">
                            <input type="checkbox" checked={incluirFirmaCoord} onChange={(e) => setIncluirFirmaCoord(e.target.checked)} />
                            <span>Incluir firma Coordinadora en PDF</span>
                          </label>
                        ) : (
                          <span className="text-[11px] text-slate-500">Al enviar, se notificará automáticamente a Coordinación.</span>
                        )}

                        <div className="flex gap-2">
                          {usuarioActual.rol !== 'AREA' && (
                            <button onClick={() => descargarPDFOficial(actual)} className="bg-[#00324D] hover:bg-slate-800 text-white text-xs font-bold px-4 py-2 rounded-lg transition">
                              📄 Descargar PDF Oficial
                            </button>
                          )}
                          <button
                            onClick={() => guardarRespuesta(actual)}
                            className="bg-[#39A900] hover:bg-[#007832] text-white text-xs font-bold px-4 py-2 rounded-lg transition"
                          >
                            {usuarioActual.rol === 'AREA' ? '📤 Enviar Respuesta a Coordinación' : '✅ Aprobar y Cerrar Caso'}
                          </button>
                        </div>
                      </div>
                    </div>

                    <div className="pt-2">
                      <p className="text-[11px] font-bold text-[#00324D] mb-1">Historial de Trazabilidad</p>
                      <div className="text-[11px] text-slate-500 space-y-0.5">
                        {(actual.historial || []).map((ev, i) => (
                          <p key={i}>• {ev}</p>
                        ))}
                      </div>
                    </div>
                  </>
                ) : (
                  <div className="py-20 text-center text-slate-400 text-sm">Selecciona un registro de la lista izquierda</div>
                )}
              </div>
            </div>
          )}
        </main>
      </div>
    </div>
  );
}