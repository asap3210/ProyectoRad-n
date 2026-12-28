const fs = require('fs');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun, Footer, PageNumber,
  AlignmentType, LevelFormat, HeadingLevel, BorderStyle, WidthType, ShadingType,
} = require('docx');

const F = 'Arial';
const W = 9638; // ancho útil A4 con márgenes de 2 cm
const p = (text, opts = {}) => new Paragraph({
  spacing: { after: 120, line: 276 }, ...opts,
  children: Array.isArray(text) ? text : [new TextRun({ text, font: F, size: 21 })],
});
const t = (text, o = {}) => new TextRun({ text, font: F, size: 21, ...o });
const b = (text) => t(text, { bold: true });
const h1 = (text) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text, font: F })] });
const num = (children, ref = 'num') => new Paragraph({ numbering: { reference: ref, level: 0 }, spacing: { after: 100, line: 276 }, children });
const bul = (children) => new Paragraph({ numbering: { reference: 'bul', level: 0 }, spacing: { after: 80, line: 276 }, children });

const border = { style: BorderStyle.SINGLE, size: 4, color: 'BFBFBF' };
const borders = { top: border, bottom: border, left: border, right: border };
const cell = (text, w, o = {}) => new TableCell({
  width: { size: w, type: WidthType.DXA }, borders,
  shading: o.head ? { fill: '1F3864', type: ShadingType.CLEAR, color: 'auto' } : (o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: 'auto' } : undefined),
  margins: { top: 60, bottom: 60, left: 90, right: 90 },
  children: [new Paragraph({ alignment: o.center ? AlignmentType.CENTER : AlignmentType.LEFT, children: [new TextRun({ text, font: F, size: 18, bold: !!o.head || !!o.bold, color: o.head ? 'FFFFFF' : undefined })] })],
});

const cols = [800, 1500, 3300, 2000, 2038];
const head = ['ID', 'Fecha', 'Prueba', 'Duración', 'Alfas (Pixet) por hora'];
const rows = [
  ['Fondo-script', '≈ 25/10 (no consta)', 'Sensor sin mascarilla, medido con script', 'varias lecturas', '18 a 24'],
  ['Bote-10min', '≈ 25/10 (no consta)', 'Sensor con el bote de granito', '≈ 10 min', '≈ 24 (4 alfas)'],
  ['P1', '≤ 26/10 (no consta)', 'Mascarilla del bote sobre el sensor, lectura 1', '8 min', '30 (4 alfas)'],
  ['P2', '≤ 26/10 (no consta)', 'Mascarilla del bote sobre el sensor, lectura 2', '20 min', '45 (15 alfas)'],
  ['P3', '≤ 2/11 (no consta)', 'Piloto: bote con granito cerrado 2 días', '13 min 55 s', '43 (10 alfas)'],
  ['A', '11/11', 'Mascarilla FFP2 expuesta al radón del bote', '1 h', '25 (25 alfas)'],
  ['B', '16/11', 'Mascarilla FFP2 sin exponer (fondo)', '3 h 51 min', '30 (117 alfas)'],
  ['C', '16/11', 'Sensor sin mascarilla (se saturó por luz)', '≈ 10 min válidos', 'no concluyente (1 alfa)'],
  ['17/11', '17/11', 'Ambiente del laboratorio, corcho tapando la luz', '3 h (una medida, leída 5 veces)', '32 (97 alfas)'],
  ['18/11', '18/11', 'Lectura "5 horas" del 18/11', 'por confirmar (≈ 4,2 h estimadas)', '≈ 27 (113 alfas)'],
  ['Plomo', 'no consta', 'Sensor tapado con plomo del propio Pixet', '1 h 29 min', '34 (51 alfas)'],
];
const table = new Table({
  width: { size: W, type: WidthType.DXA }, columnWidths: cols,
  rows: [
    new TableRow({ tableHeader: true, children: head.map((x, i) => cell(x, cols[i], { head: true, center: i === 4 })) }),
    ...rows.map((r, k) => new TableRow({ cantSplit: true, children: r.map((x, i) => cell(x, cols[i], { fill: k === 5 ? 'FCE4D6' : (k % 2 ? 'F7F7F7' : undefined), center: i === 4 })) })),
  ],
});

const img = (file, w, h) => new Paragraph({
  alignment: AlignmentType.CENTER, spacing: { before: 80, after: 160 },
  children: [new ImageRun({ type: 'png', data: fs.readFileSync(file), transformation: { width: w, height: h }, altText: { title: file, description: file, name: file } })],
});

const doc = new Document({
  creator: 'Claude', title: 'Pruebas con el MiniPIX: conclusiones y sugerencias',
  styles: {
    default: { document: { run: { font: F, size: 21 } } },
    paragraphStyles: [
      { id: 'Title', name: 'Title', basedOn: 'Normal', run: { size: 40, bold: true, font: F, color: '1F3864' }, paragraph: { spacing: { after: 60 } } },
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 28, bold: true, font: F, color: '1F3864' }, paragraph: { spacing: { before: 280, after: 120 }, keepNext: true, outlineLevel: 0 } },
    ],
  },
  numbering: {
    config: [
      { reference: 'num', levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 360 } } } }] },
      { reference: 'sug', levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 360 } } } }] },
      { reference: 'bul', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 280 } } } }] },
    ],
  },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1134, right: 1134, bottom: 1134, left: 1134 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: 'Proyecto FFP2 + radón con MiniPIX · página ', font: F, size: 16, color: '7F7F7F' }), new TextRun({ children: [PageNumber.CURRENT], font: F, size: 16, color: '7F7F7F' })] })] }) },
    children: [
      new Paragraph({ style: 'Title', children: [new TextRun({ text: 'Pruebas con el MiniPIX: conclusiones y sugerencias', font: F })] }),
      p([t('Proyecto de mascarillas FFP2 y radón de granito · MiniPIX H10-W0314 (n.º serie 3027), Pixet Basic 1.8.3, modo Tracking · 19 de noviembre de 2026', { color: '595959', size: 18 })]),
      p([t('Los números salen del Excel adjunto '), b('Recopilacion_tests_radon_MiniPIX.xlsx'), t(', que recoge todas las pruebas, sus lecturas, los ritmos con intervalos de confianza y las comparaciones.')]),

      h1('1. Qué pruebas se han hecho'),
      p('Once pruebas o grupos de lecturas desde octubre. La columna de la derecha es la tasa de la clase "alfa" que marca Pixet; no son todas alfas reales, como se explica más abajo.'),
      table,
      p([t('Las fechas "no consta" son aproximadas (la de la conversación donde se analizó cada prueba). Las lecturas del 17/11 son una sola medida leída a los 30 min, 1 h 5 min, 2 h y 3 h, no pruebas distintas. En el 18/11 y en tres lecturas del 17/11 la duración se ha estimado con el número de eventos.', { size: 18, color: '595959' })], { spacing: { before: 100, after: 120 } }),

      h1('2. Conclusiones'),
      num([b('Ninguna prueba muestra todavía radón retenido por la mascarilla. '), t('La mascarilla expuesta (A) da 25 alfas por hora, la sin exponer (B) 30, el ambiente 32 y el plomo 34. En A la señal neta estimada es 0, con un límite superior de unas 8 alfas, frente a las 25 a 364 que preveía el cálculo del diseño. Desde octubre ningún montaje ha pasado de unas 45 alfas por hora.')]),
      num([b('La clase "alfa" de Pixet no está midiendo alfas externas. '), t('Con plomo encima del sensor sale lo mismo que sin él (×1,05; p = 0,79), y el plomo detiene cualquier alfa externa. En la lectura de 3 h, 65 de las 97 "alfas" tienen menos de 300 keV, energía de electrón o muón. Solo 25 superan 2 MeV, y esas son las candidatas a alfas reales.')]),
      num([b('Las alfas de alta energía cambian con el tiempo de medida, y el plomo no lo ha aclarado. '), t('En el 17/11 suben de 3,7 por hora en la primera hora a 8,4 y a 13,5 (última hora frente a la primera: p = 0,03). El 18/11 muestra una pauta parecida (≈1 y luego ≈11 por hora, con duraciones estimadas). El plomo dio 4 en 1 h 29 min (2,7 por hora): igual que la primera hora del ambiente (p = 0,91) y por debajo de la media de 3 h (p = 0,03). Como la lectura con plomo fue corta, no se sabe si habría subido también. Que haya alfas de alta energía bajo plomo indica que al menos algunas no son externas.')]),
      img('/home/claude/word/c2.png', 600, 293),
      num([b('El detector y el recuento son coherentes. '), t('Los muones salen a 52–57 por hora en A, B, ambiente y plomo, y el total se mantiene en 460–510 por hora. La mascarilla reduce los electrones unas 8 veces y los puntos unas 4 respecto al sensor al aire (prueba C, parcial y con luz), y no los muones, como se espera.')]),
      num([b('Los excesos aislados no resisten una lectura estricta. '), t('En A, 11 de las 25 alfas llegaron en los primeros 10 min (esperadas ≈5, p = 0,015), pero se hicieron siete comparaciones sin corregir y tras ver los datos. En P2, 15 alfas en 20 min dan p = 0,08 frente a 30 por hora; en el piloto, la señal neta es 0,9 σ.')]),
      img('/home/claude/word/c1.png', 600, 307),

      h1('3. Lo que todavía no se puede afirmar'),
      bul([t('Que la mascarilla haya retenido radón, ni que no lo haya hecho: no se alcanza la sensibilidad necesaria.')]),
      bul([t('Que el plomo elimine las alfas externas: falta una lectura larga con plomo, comparada a igual tiempo de medida.')]),
      bul([t('Que los umbrales de alfa (≥ 2 MeV, tamaño y forma) sean correctos: no se han validado con una fuente alfa conocida, y la energía de Pixet no está calibrada para alfas.')]),
      bul([t('Ningún resultado se ha repetido, y las comparaciones entre tramos se hicieron después de ver los datos. Son indicios, no pruebas.')]),

      h1('4. Sugerencias, por orden de utilidad'),
      new Paragraph({ numbering: { reference: 'sug', level: 0 }, spacing: { after: 100, line: 276 }, children: [b('Medir una fuente alfa conocida durante 10 min '), t('(Am-241 o el electrodo de torio del kit EDU, si el laboratorio lo tiene). Es lo que valida los umbrales y enseña cómo se ve una alfa real en Pixet.')] }),
      new Paragraph({ numbering: { reference: 'sug', level: 0 }, spacing: { after: 100, line: 276 }, children: [b('Repetir el plomo durante 3 h o más, alternado con el ambiente el mismo día, '), t('con la misma duración y las mismas condiciones, para comparar a igual tiempo desde el inicio. Es la prueba que decide si las alfas de alta energía son externas.')] }),
      new Paragraph({ numbering: { reference: 'sug', level: 0 }, spacing: { after: 100, line: 276 }, children: [b('Cambiar la configuración de Pixet: '), t('Sum desactivado y registro de clústeres (.clog) activado. Así cada evento queda con su hora, energía y forma, y se puede reclasificar. Un fotograma de 5 s en vez de 1,5 s baja el tiempo muerto del ≈4 % al ≈1 % sin perder resolución útil. Exportar siempre el .clog, el Timeline y el espectro, y usar los mismos ajustes en las lecturas que se comparen.')] }),
      new Paragraph({ numbering: { reference: 'sug', level: 0 }, spacing: { after: 100, line: 276 }, children: [b('Medir el ambiente 5 o 6 h con Sum desactivado '), t('para ver si el aumento de alfas continúa y si está en un sitio del sensor o repartido. Probar la hipótesis de depósito de descendientes sobre el sensor (no confirmada).')] }),
      new Paragraph({ numbering: { reference: 'sug', level: 0 }, spacing: { after: 100, line: 276 }, children: [b('Reforzar la señal de la mascarilla: '), t('más radón (más granito o más días cerrado; un mineral solo con visto bueno del responsable de seguridad), bombeo de 60 a 90 min, menos de 1 min hasta el sensor (cada minuto se pierde ≈2 %), cara de captura hacia el sensor y circuito sellado. Medir 2 h o más para ver la caída con semiperiodo de ≈37 min.')] }),
      new Paragraph({ numbering: { reference: 'sug', level: 0 }, spacing: { after: 100, line: 276 }, children: [b('Fijar antes de medir cuánta señal hace falta. '), t('Con 4 a 8 alfas de alta energía por hora de fondo, el límite de detección es de unas 12 a 16 alfas netas por hora; con la clase completa de Pixet (≈30 por hora), unas 28. Si el cálculo no promete eso, hay que cambiar el montaje antes de repetir.')] }),
      new Paragraph({ numbering: { reference: 'sug', level: 0 }, spacing: { after: 100, line: 276 }, children: [b('Repetir cada condición al menos 3 veces '), t('y decidir las comparaciones antes de ver los datos. Proteger siempre el sensor de la luz (la prueba C se saturó) y anotar en una tabla fecha, hora de inicio, duración, ajustes y preparación de la mascarilla.')] }),

      h1('5. Datos que faltan para cerrar el informe'),
      bul([t('Duración real, hora de inicio y condiciones de la lectura del 18/11, y qué espectro e imagen pertenecen a cada lectura.')]),
      bul([t('Fecha, grosor del plomo y condiciones de la lectura con plomo.')]),
      bul([t('Fechas exactas de P1, P2, P3 y de las pruebas de fondo de octubre, y el tiempo entre el muestreo y la lectura en cada una.')]),
      bul([t('Confirmar que las cinco últimas capturas del 17/11 (A: 2700/2700) son una sola medida continua.')]),
    ],
  }],
});
Packer.toBuffer(doc).then(buf => { fs.writeFileSync('/home/claude/word/Conclusiones_pruebas_MiniPIX.docx', buf); console.log('ok'); });
