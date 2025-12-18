
const pptxgen = require("pptxgenjs");

function addSources(slide, sources){
  slide.addNotes("[Sources]\n" + sources.map(s => "- " + s).join("\n") + "\n[/Sources]\n");
}

function addTopBar(slide, title){
  slide.addShape(pptx.ShapeType.rect, { x:0, y:0, w:13.333, h:0.55, fill:{color:"0B1020"} });
  slide.addText(title, { x:0.6, y:0.12, w:12.2, h:0.35, color:"FFFFFF", fontFace:"Aptos Display", fontSize:16, bold:true });
}

function addFooter(slide, text){
  slide.addShape(pptx.ShapeType.rect, { x:0, y:7.15, w:13.333, h:0.35, fill:{color:"0B1020"} });
  slide.addText(text, { x:0.6, y:7.21, w:12.2, h:0.25, color:"B9C4E5", fontFace:"Aptos", fontSize:10 });
}

function addBullets(slide, items, x,y,w,h, fontSize=16){
  slide.addText(items.map(t => ({ text:t, options:{ bullet:{ indent:18 }, hanging:6 } })), {
    x, y, w, h,
    fontFace:"Aptos",
    fontSize,
    color:"0B1020",
    valign:"top",
    paraSpaceAfter:6
  });
}

function box(slide, x,y,w,h, title){
  slide.addShape(pptx.ShapeType.roundRect, { x, y, w, h, fill:{color:"FFFFFF"}, line:{color:"D7DCEB"} });
  slide.addText(title, { x:x+0.25, y:y+0.15, w:w-0.5, h:0.3, fontFace:"Aptos Display", fontSize:14, bold:true, color:"0B1020" });
}

const sourcesCore = [
  "https://boletin.anmat.gob.ar/BO/Disposicion_2069-2018.pdf",
  "https://www.argentina.gob.ar/normativa/nacional/disposici%C3%B3n-2069-2018-307891"
];

const pptx = new pptxgen();
pptx.layout = "LAYOUT_WIDE";
pptx.author = "A206918";
pptx.company = "COFARSUR (sitio interno)";

pptx.theme = { headFontFace:"Aptos Display", bodyFontFace:"Aptos", lang:"es-AR" };

// Slide 1: portada
{
  const slide = pptx.addSlide();
  slide.background = { color:"0B1020" };
  slide.addText("Disposición ANMAT 2069/2018", { x:0.8, y:2.0, w:11.8, h:0.7, color:"FFFFFF", fontFace:"Aptos Display", fontSize:40, bold:true });
  slide.addText("Buenas Prácticas de Distribución de Medicamentos\n(Anexo — estructura capítulo por capítulo)", { x:0.8, y:2.85, w:11.8, h:1.0, color:"B9C4E5", fontFace:"Aptos", fontSize:18 });
  slide.addText("A206918", { x:0.8, y:5.95, w:11.8, h:0.4, color:"76C7FF", fontFace:"Aptos Display", fontSize:18, bold:true });
  slide.addShape(pptx.ShapeType.roundRect, { x:0.8, y:6.45, w:3.8, h:0.55, fill:{color:"111A33"}, line:{color:"1F2A52"} });
  slide.addText("Capítulos 1–10 + definiciones", { x:1.05, y:6.58, w:3.4, h:0.3, color:"E8EEFC", fontFace:"Aptos", fontSize:12 });
  addSources(slide, sourcesCore);
}

// Slide 2: agenda
{
  const slide = pptx.addSlide();
  slide.background = { color:"F6F7FB" };
  addTopBar(slide, "A206918 — Mapa del Anexo (BPD)");
  slide.addText("Estructura del documento", { x:0.8, y:0.95, w:11.8, h:0.5, fontFace:"Aptos Display", fontSize:28, bold:true, color:"0B1020" });

  box(slide, 0.8, 1.6, 5.9, 4.95, "Secciones iniciales");
  addBullets(slide, [
    "Introducción",
    "Propósito",
    "Alcances",
    "Definiciones (al final)"
  ], 1.05, 2.05, 5.4, 4.2, 16);

  box(slide, 6.9, 1.6, 5.65, 4.95, "Capítulos (1–10)");
  addBullets(slide, [
    "1. Gestión de la Calidad",
    "2. Cadena legal de abastecimiento",
    "3. Documentación",
    "4. Personal",
    "5. Instalaciones y equipos",
    "6. Operaciones",
    "7. Actividades contratadas",
    "8. Reclamos / devoluciones / retiros / ilegítimos",
    "9. Auto‑inspecciones",
    "10. Transporte"
  ], 7.15, 2.05, 5.15, 4.2, 14);

  addFooter(slide, "Referencia: Disposición ANMAT 2069/2018 — Anexo “Buenas Prácticas de Distribución de Medicamentos”.");
  addSources(slide, sourcesCore);
}

// Slide 3: propósito + alcance (síntesis)
{
  const slide = pptx.addSlide();
  slide.background = { color:"F6F7FB" };
  addTopBar(slide, "Marco general");
  slide.addText("Propósito y alcance (síntesis)", { x:0.8, y:0.95, w:11.8, h:0.5, fontFace:"Aptos Display", fontSize:28, bold:true, color:"0B1020" });

  box(slide, 0.8, 1.6, 12.45, 2.2, "Propósito (qué busca)");
  addBullets(slide, [
    "Conducir almacenamiento y distribución para mantener calidad e integridad del medicamento.",
    "Prevenir el ingreso de medicamentos ilegítimos a la cadena legal.",
    "Estandarizar operaciones con documentación, registros y enfoque basado en riesgo."
  ], 1.05, 2.05, 11.95, 1.6, 16);

  box(slide, 0.8, 4.1, 12.45, 2.25, "Alcance (dónde aplica)");
  addBullets(slide, [
    "Aplica a almacenamiento, distribución y transporte de medicamentos (excluye dispensa al público).",
    "Puede adaptarse a productos en investigación (farmacología clínica).",
    "Incluye gestión de cadena de frío y productos con controles especiales cuando corresponda."
  ], 1.05, 4.55, 11.95, 1.65, 16);

  addFooter(slide, "En implementación: primero sistema de calidad + documentación; luego infraestructura, operaciones y transporte.");
  addSources(slide, sourcesCore);
}

const chapters = [
  {
    n:1, t:"Capítulo 1 — Gestión de la Calidad",
    purpose:"Define el Sistema de Gestión de la Calidad que sostiene las BPD (roles, procesos, recursos, documentos) y la mejora continua.",
    keys:[
      "Sistema documentado bajo Dirección Técnica y Dirección (manual o equivalente).",
      "Registros en tiempo real; gestión de desvíos, investigación y CAPA.",
      "Control de cambios y contingencias.",
      "Trazabilidad y rastreo de productos.",
      "Auto‑inspecciones al menos anuales; gestión de riesgos proporcional."
    ],
    evidence:[
      "Manual de calidad; mapa de procesos.",
      "POE de desvíos, CAPA, control de cambios.",
      "Plan de contingencias; registros de incidentes.",
      "Programa e informes de autoinspección.",
      "Matriz/registro de riesgos."
    ]
  },
  {
    n:2, t:"Capítulo 2 — Cadena legal de abastecimiento",
    purpose:"Evitar el ingreso de medicamentos ilegítimos asegurando legitimidad y procedencia; operar sólo con actores habilitados.",
    keys:[
      "Responsabilidad del distribuidor sobre legitimidad y procedencia.",
      "Prohibición de adquirir/entregar a establecimientos no autorizados.",
      "Procedencia conocida y documentada.",
      "Verificar registro/autorización al alta de producto.",
      "Evaluación de proveedores y destinatarios previa a transacciones."
    ],
    evidence:[
      "Matriz de proveedores/destinatarios aprobados.",
      "Habilitaciones sanitarias verificadas + registro.",
      "Criterios para detectar operaciones inusuales.",
      "Registros de alta de producto y verificación.",
      "Listados actualizados in situ."
    ]
  },
  {
    n:3, t:"Capítulo 3 — Documentación",
    purpose:"Asegurar trazabilidad, reproducibilidad y evidencia: control de documentos, POE y registros.",
    keys:[
      "Documentación evita errores por comunicación verbal y reconstruye historial.",
      "Incluye POE, instructivos, contratos, registros y documentación comercial.",
      "Lenguaje claro; acceso del personal; disponibilidad para Autoridad Sanitaria.",
      "Control de cambios: fecha/firma; lectura del original; archivo de obsoletos.",
      "Registros en tiempo real, firmados; conservación mínima de 2 años."
    ],
    evidence:[
      "Lista maestra documental; control de versiones.",
      "POE críticos vigentes (recepción, cadena de frío, limpieza, retiros).",
      "Registros firmados y trazables.",
      "Política de correcciones y auditoría documental.",
      "Sistema de recuperación rápida (papel o electrónico)."
    ]
  },
  {
    n:4, t:"Capítulo 4 — Personal",
    purpose:"Asegurar competencia y responsabilidad: roles claros, Dirección Técnica farmacéutica y capacitación continua.",
    keys:[
      "Personal suficiente y competente; responsabilidades definidas.",
      "Organigrama + descripciones de puesto + planes de suplencia.",
      "Dirección Técnica a cargo de profesional farmacéutico (delegación ≠ responsabilidad).",
      "DT asegura BPD, legitimidad, conservación, trazabilidad, retiros y sistema de calidad.",
      "Entrenamiento inicial y continuo; específico para productos de manejo especial."
    ],
    evidence:[
      "Organigrama y perfiles de cargo.",
      "Designación DT y delegaciones documentadas.",
      "Plan anual de capacitación + evaluaciones.",
      "Matriz de competencias por rol.",
      "Registros de entrenamiento (cadena de frío, control especial)."
    ]
  },
  {
    n:5, t:"Capítulo 5 — Instalaciones y equipos",
    purpose:"Traducir la calidad a infraestructura: diseño, segregación, limpieza/seguridad, control ambiental, cadena de frío, sistemas y validaciones.",
    keys:[
      "Instalaciones diseñadas para mantener condiciones; control de plagas y superficies limpias.",
      "Zonas identificadas y segregadas (no conformes, evaluación, investigación, control especial).",
      "Limpieza con registros; seguridad e incendios; materiales para derrames.",
      "Mapeo térmico; monitoreo continuo con equipos calibrados; alarmas y gestión de desvíos.",
      "Cadena de frío con energía alternativa; mantenimiento preventivo; validación de sistemas y backups."
    ],
    evidence:[
      "Plano de áreas y segregación.",
      "Mapeo térmico; ubicaciones de sensores/registradores.",
      "Certificados de calibración; registros de alarmas.",
      "PM (mantenimiento preventivo) y verificaciones de equipos frigoríficos.",
      "Validaciones/calificaciones (incluye IT) + backups."
    ]
  },
  {
    n:6, t:"Capítulo 6 — Operaciones",
    purpose:"Regular la operación diaria: recepción, almacenamiento, no conformes, preparación de pedidos, despacho y trazabilidad (SNT).",
    keys:[
      "Recepción: proveedor aprobado, documentación, inspección de daños; registro con datos mínimos.",
      "Almacenamiento: áreas definidas, orden por lote/vencimiento; inventarios y discrepancias.",
      "Segregación de vencidos/no conformes; disposición segura y registrada.",
      "Cadena de frío: programación, acondicionamiento y controles según análisis de riesgo.",
      "Despacho sólo a destinatarios habilitados; para SNT: informes en tiempo real y datos GLN/CUFE cuando aplique."
    ],
    evidence:[
      "Registros de recepción y liberación.",
      "Inventarios y conciliaciones.",
      "Registros de segregación y destrucción.",
      "POE picking/packing; evidencia de control de temperatura.",
      "Remitos/facturas con datos mínimos; logs SNT (si aplica)."
    ],
    extraSources:["https://www.argentina.gob.ar/sites/default/files/anmat_traza_med_manual_bpt_v1_0_2015-02-18.pdf"]
  },
  {
    n:7, t:"Capítulo 7 — Actividades contratadas",
    purpose:"Tercerizar sin perder control: acuerdos escritos, evaluación de competencia y auditorías según riesgo.",
    keys:[
      "Definir, acordar y controlar actividades contratadas para evitar impactos en integridad.",
      "Acuerdo escrito con obligaciones claras.",
      "Contratante responsable de lo encomendado.",
      "Auditorías al inicio y ante cambios; posibilidad de auditar en cualquier momento.",
      "No subcontratar sin evaluación y aprobación previa; mecanismos de comunicación."
    ],
    evidence:[
      "Contratos vigentes y anexos técnicos.",
      "Evaluación de competencia del contratado.",
      "Auditorías y seguimiento de hallazgos.",
      "Registros de comunicación y gestión de incidentes.",
      "Control de subcontratación."
    ]
  },
  {
    n:8, t:"Capítulo 8 — Reclamos, devoluciones, retiros e ilegítimos",
    purpose:"Gestión de incidentes: investigar reclamos, controlar devoluciones, ejecutar retiros y actuar ante ilegítimos.",
    keys:[
      "Reclamos: investigar según POE, registrar y aplicar CAPA; notificar cuando corresponda.",
      "Devoluciones: segregar; reingreso a stock sólo con evaluación, evidencia y aprobación DT.",
      "Cadena de frío en devoluciones: evidencia fehaciente de conservación.",
      "Retiros: capacidad inmediata; prueba de eficacia al menos anual; registros en tiempo real.",
      "Ilegítimos: segregación e identificación inmediata; notificación a Autoridad Sanitaria."
    ],
    evidence:[
      "Registro de reclamos e investigaciones; CAPA.",
      "Área segregada + registros de devoluciones y decisiones.",
      "Procedimiento de retiro y prueba anual.",
      "Listas de destinatarios y comunicación de retiro.",
      "Registros de sospechas de ilegítimos y notificaciones."
    ]
  },
  {
    n:9, t:"Capítulo 9 — Auto‑inspecciones",
    purpose:"Verificar la aplicación real de BPD y activar mejora continua con informes, causas y seguimiento.",
    keys:[
      "Programa de autoinspecciones que abarque todos los aspectos BPD.",
      "Ejecución imparcial y detallada por personal competente.",
      "Instrucciones escritas; registros e informes con observaciones.",
      "Determinación de causas; CAPA documentadas y seguidas.",
      "Auditorías externas ayudan, pero no reemplazan autoinspecciones."
    ],
    evidence:[
      "Plan anual y cronograma.",
      "Checklists por proceso/capítulo.",
      "Informes con observaciones y evidencia de cierre.",
      "Registro de seguimiento y verificación de efectividad.",
      "Calificación/competencia de auditores internos."
    ]
  },
  {
    n:10, t:"Capítulo 10 — Transporte",
    purpose:"Proteger calidad e integridad durante transporte, trasbordos y entrega, con enfoque basado en riesgo.",
    keys:[
      "Proteger contra roturas, adulteración y robo; mantener condiciones del titular.",
      "Demostrar que no hubo exposición a condiciones que comprometan calidad/integridad.",
      "POE de operación y mantenimiento; limpieza y seguridad.",
      "Monitoreo ambiental cuando corresponda según evaluación de riesgo.",
      "Trasbordo: minimizar tiempos; áreas con acceso restringido y control ambiental; contenedores/embalaje seleccionados y etiquetados."
    ],
    evidence:[
      "Evaluación de riesgo de rutas/temperaturas.",
      "Registros de temperatura (cuando aplique) + calibración.",
      "Mantenimiento de vehículos/equipos; limpieza.",
      "Contratos y auditorías a transportistas (si terceros).",
      "Calificación de embalajes/contenedores; etiquetado de manipulación."
    ]
  }
];

function addChapterSlide(ch){
  const slide = pptx.addSlide();
  slide.background = { color:"F6F7FB" };
  addTopBar(slide, ch.t);

  slide.addText(ch.purpose, { x:0.8, y:0.85, w:12.45, h:0.8, fontFace:"Aptos", fontSize:16, color:"0B1020" });

  box(slide, 0.8, 1.75, 6.05, 5.1, "Claves del capítulo");
  addBullets(slide, ch.keys, 1.05, 2.2, 5.55, 4.45, 14);

  box(slide, 7.2, 1.75, 6.05, 5.1, "Evidencias típicas");
  addBullets(slide, ch.evidence, 7.45, 2.2, 5.55, 4.45, 14);

  addFooter(slide, "A206918 — síntesis para capacitación. Referencia: texto oficial del Anexo.");
  const src = ch.extraSources ? sourcesCore.concat(ch.extraSources) : sourcesCore;
  addSources(slide, src);
}

chapters.forEach(addChapterSlide);

// Slide final: cierre
{
  const slide = pptx.addSlide();
  slide.background = { color:"F6F7FB" };
  addTopBar(slide, "Cierre");
  slide.addText("Checklist de implementación (macro)", { x:0.8, y:0.95, w:12.45, h:0.5, fontFace:"Aptos Display", fontSize:28, bold:true, color:"0B1020" });

  box(slide, 0.8, 1.6, 12.45, 4.9, "Ruta sugerida (de “papel” a “control real”)");
  addBullets(slide, [
    "1) Sistema de calidad (Cap. 1): roles, procesos, desvíos/CAPA, riesgos.",
    "2) Documentación (Cap. 3): POE y registros que prueben el control.",
    "3) Personal (Cap. 4): competencias y entrenamiento efectivo.",
    "4) Instalaciones y equipos (Cap. 5): temperatura, segregación, validaciones.",
    "5) Operaciones y trazabilidad (Cap. 6): recepción→almacenamiento→despacho; SNT cuando aplique.",
    "6) Transporte (Cap. 10): riesgo de ruta, embalaje, monitoreo, incidentes.",
    "7) Respuesta y mejora (Cap. 8 y 9): reclamos, retiros, ilegítimos, autoinspecciones."
  ], 1.05, 2.05, 11.95, 4.2, 16);

  slide.addText("Material extra: A206918 (sitio) incluye glosario, links y videos para capacitación.", { x:0.8, y:6.65, w:12.45, h:0.4, fontFace:"Aptos", fontSize:12, color:"0B1020" });

  addFooter(slide, "Fin — Disposición ANMAT 2069/2018.");
  addSources(slide, sourcesCore);
}

pptx.writeFile({ fileName: "A206918_ANMAT_2069_2018.pptx" });
