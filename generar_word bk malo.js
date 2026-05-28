// este script creó el word "Transurfing_vol_1.doc". Genera un word sin formato A4 y las letras las interpreta todo mal onda "CAPÃTULO I".

// ============================================================
// Procesador de archivo .doc de Transurfing (Vadim Zeland)
// Mejorado: interpreta índice, títulos, subtítulos, formato.
// Interlineado aumentado y limpieza de caracteres no deseados.
// ============================================================

const fs = require('fs');
const path = require('path');

// Leer el archivo .doc como texto (codificación latin1 para preservar caracteres especiales)
const inputFile = process.argv[2] || 'Transurfing_vol_1.doc';
const outputFile = process.argv[3] || 'Transurfing_vol_1_formateado.doc';

let content = fs.readFileSync(inputFile, 'latin1');

// ============================================================
// 1. LIMPIEZA INICIAL: eliminar caracteres raros y normalizar saltos de línea
// ============================================================
// Reemplazar múltiples espacios en blanco y saltos de línea excesivos
content = content.replace(/\r\n/g, '\n');  // unificar saltos de línea
content = content.replace(/\r/g, '\n');
content = content.replace(/[ \t]+/g, ' '); // espacios múltiples a uno solo
content = content.replace(/\n{3,}/g, '\n\n'); // máx 2 saltos de línea seguidos

// Eliminar caracteres no imprimibles comunes
content = content.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '');

// ============================================================
// 2. DETECCIÓN DE ESTRUCTURA: Título principal, índice, capítulos
// ============================================================
// Buscar título principal: suele estar cerca del inicio con "TRANSURFING" y "Vadim Zeland"
let titulo = "Transurfing - El susurro de las estrellas de madrugada";
const tituloMatch = content.match(/(?:TRANSURFING\s*\d*\s*-\s*[^\n]{5,80})/i);
if (tituloMatch) titulo = tituloMatch[0].trim();

// Detectar índice: secciones con "ÍNDICE" o "CONTENIDO" y luego líneas con puntos suspensivos o números
let tieneIndice = false;
let indiceFin = 0;
const idxMatch = content.match(/ÍNDICE|CONTENIDO|TABLA DE CONTENIDO/i);
if (idxMatch) {
    tieneIndice = true;
    // Buscar dónde termina el índice (aproximadamente cuando aparece "CAPÍTULO" o "Introducción")
    const afterIdx = content.indexOf(idxMatch[0]) + idxMatch[0].length;
    const nextCap = content.indexOf("CAPÍTULO", afterIdx);
    const nextIntro = content.indexOf("Introducción", afterIdx);
    indiceFin = Math.min(nextCap > 0 ? nextCap : Infinity, nextIntro > 0 ? nextIntro : Infinity);
    if (indiceFin === Infinity) indiceFin = content.length;
}

// ============================================================
// 3. FUNCIÓN PARA DETECTAR NIVELES DE TÍTULOS
// ============================================================
function getHeadingLevel(line) {
    const upper = line.toUpperCase();
    // Capítulos principales: "CAPÍTULO I", "CAPÍTULO II", etc.
    if (/^CAP[ÍI]TULO\s+[IVXLCDM]+/.test(upper) || /^CHAPTER\s+\d+/i.test(upper)) {
        return 1;
    }
    // Subtítulos dentro de capítulo: "Intención", "Diapositivas", etc. (líneas cortas, a menudo solas)
    if (/^(INTENCI[ÓO]N|DIAPOSITIVAS|EL ALMA Y LA MENTE|OBJETIVOS Y PUERTAS|INTRODUCCI[ÓO]N|RESUMEN|EXTRACTO)/i.test(line.trim())) {
        return 2;
    }
    // Sub-subtítulos: "Despertar en el sueño", "Espacio de los sueños", etc.
    if (/^[A-ZÁÉÍÓÚÑ][a-záéíóúñ]+(\s+[A-Z][a-z]*)*$/.test(line.trim()) && line.trim().length < 60 && line.trim().length > 4) {
        // Evitar falsos positivos: no es frase común
        const noSubtitles = /(que|con|para|por|una|unas|los|las|del|al)/i;
        if (!noSubtitles.test(line) && line.trim().length < 50) return 3;
    }
    return 0;
}

// ============================================================
// 4. PROCESAR LÍNEA POR LÍNEA APLICANDO FORMATO HTML (para .doc)
// ============================================================
const lines = content.split('\n');
let htmlLines = [];
let inIndice = false;
let lineNumber = 0;
let currentChapter = '';

// Cabecera HTML para documentos Word (interlineado 1.5, márgenes mejorados)
htmlLines.push(`<html>
<head>
<meta charset="UTF-8">
<style>
body {
    font-family: 'Times New Roman', Times, serif;
    font-size: 12pt;
    margin: 2.5cm auto;
    width: 90%;
    line-height: 1.6;  /* Interlineado ampliado */
}
h1 {
    font-size: 18pt;
    font-weight: bold;
    text-align: center;
    margin-top: 30px;
    margin-bottom: 15px;
    line-height: 1.4;
}
h2 {
    font-size: 16pt;
    font-weight: bold;
    margin-top: 25px;
    margin-bottom: 10px;
    color: #2c3e50;
    line-height: 1.4;
}
h3 {
    font-size: 14pt;
    font-weight: bold;
    margin-top: 15px;
    margin-bottom: 8px;
    color: #34495e;
    line-height: 1.4;
}
p {
    margin: 0 0 8px 0;
    text-align: justify;
    line-height: 1.6;
}
.indice {
    font-family: 'Courier New', monospace;
    font-size: 11pt;
    margin: 5px 0;
    line-height: 1.4;
}
.indice-item {
    margin-left: 20px;
}
.capitulo-separator {
    border-top: 2px solid #aaa;
    margin: 25px 0 15px 0;
}
</style>
</head>
<body>
<h1>${titulo}</h1>
`);

for (let i = 0; i < lines.length; i++) {
    let line = lines[i].trim();
    if (line.length === 0) {
        // Saltos de línea controlados: añadir <br> solo si no estamos en un encabezado
        if (htmlLines[htmlLines.length-1] !== '<br>' && !htmlLines[htmlLines.length-1].startsWith('<h')) {
            htmlLines.push('<br>');
        }
        continue;
    }

    // Detectar bloque de índice (solo para dar formato especial)
    if (tieneIndice && i < indiceFin && (line.includes('ÍNDICE') || line.includes('CAPÍTULO') || line.includes('...') || /^\s*\d+/.test(line))) {
        if (!inIndice) {
            htmlLines.push('<div class="indice"><strong>ÍNDICE</strong><br>');
            inIndice = true;
        }
        // Limpiar línea de índice: eliminar espacios sobrantes, puntos suspensivos a espacios
        let idxLine = line.replace(/\.{2,}/g, ' ').replace(/\s+/g, ' ').trim();
        if (idxLine.length > 0) {
            htmlLines.push(`<div class="indice-item">${idxLine}</div>`);
        }
        continue;
    } else if (inIndice && (line.includes('CAPÍTULO') || line.includes('Introducción'))) {
        inIndice = false;
        htmlLines.push('</div>');
    }

    // Detectar nivel de título
    const level = getHeadingLevel(line);
    
    if (level === 1) {
        // Capítulo principal
        currentChapter = line;
        htmlLines.push('<div class="capitulo-separator"></div>');
        htmlLines.push(`<h1>${line}</h1>`);
    } 
    else if (level === 2) {
        htmlLines.push(`<h2>${line}</h2>`);
    }
    else if (level === 3) {
        htmlLines.push(`<h3>${line}</h3>`);
    }
    else {
        // Texto normal: eliminar marcadores de página o números de página sueltos
        let cleanLine = line.replace(/^\s*\d+\s*$/, ''); // líneas que son solo números
        if (cleanLine.length > 0 && !cleanLine.match(/^\d+$/)) {
            // Unir párrafos que fueron separados por error
            if (htmlLines[htmlLines.length-1] && !htmlLines[htmlLines.length-1].startsWith('<p') && !htmlLines[htmlLines.length-1].startsWith('<h')) {
                htmlLines[htmlLines.length-1] = htmlLines[htmlLines.length-1].replace('<br>', '') + ' ' + cleanLine;
            } else {
                htmlLines.push(`<p>${cleanLine}</p>`);
            }
        }
    }
}

// Cerrar índice si quedó abierto
if (inIndice) htmlLines.push('</div>');

htmlLines.push('</body></html>');

// ============================================================
// 5. POSTPROCESAMIENTO: limpiar duplicados de etiquetas y mejorar espacios
// ============================================================
let finalHtml = htmlLines.join('\n');
// Eliminar párrafos vacíos
finalHtml = finalHtml.replace(/<p>\s*<\/p>/g, '');
// Evitar múltiples <br> seguidos
finalHtml = finalHtml.replace(/(<br>\s*){3,}/g, '<br><br>');
// Asegurar que los títulos no tengan doble espaciado extra
finalHtml = finalHtml.replace(/<\/h1>\s*<br>/g, '</h1>');
finalHtml = finalHtml.replace(/<\/h2>\s*<br>/g, '</h2>');
finalHtml = finalHtml.replace(/<\/h3>\s*<br>/g, '</h3>');

// ============================================================
// 6. GUARDAR ARCHIVO .doc (formato HTML que Word interpreta bien)
// ============================================================
fs.writeFileSync(outputFile, finalHtml, 'utf8');
console.log(`✅ Archivo procesado y guardado como: ${outputFile}`);
console.log(`📘 Título detectado: ${titulo}`);
console.log(`📑 Índice detectado: ${tieneIndice ? 'Sí' : 'No'}`);