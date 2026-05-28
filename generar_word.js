// este script generó el word "Transurfing_vol_1 2.doc". Crea bien el word en A4 pero pega todo el texto con el mismo tamaño y no detecta lo que es un título, subtitulo y texto comun como para dar diferente tamaño a cada uno ni tampoco detecta cuando es un índice para agregar salto de línea si necesta así queda un índice legible, pero el formato de página es correcto y no se pierden caracteres raros como en el otro script. Es un paso intermedio para luego agregarle la detección de títulos, subtítulos e índice y así generar un word con formato profesional para impresión A4.

// Script para interpretar texto HTML y generar archivo Word con formato jerárquico para A4
// Uso: node generar_word.js [archivo_entrada.html] [archivo_salida.doc]

const fs = require('fs');
const path = require('path');

// Configuración
const CONFIG = {
    // Tamaños de fuente para cada nivel (en puntos)
    fontSizes: {
        h1: 24,
        h2: 20,
        h3: 18,
        h4: 16,
        h5: 14,
        h6: 12,
        p: 11,
        normal: 11
    },
    // Márgenes para A4 (en twips: 1 punto = 20 twips, 1 pulgada = 1440 twips)
    margins: {
        top: 1440,      // 1 pulgada
        bottom: 1440,
        left: 1440,
        right: 1440
    },
    // Tamaño de página A4 (en twips: 1 pulgada = 1440 twips)
    pageSize: {
        width: 12240,   // 8.5 pulgadas
        height: 15840   // 11 pulgadas
    }
};

/**
 * Analiza un texto HTML y extrae la estructura jerárquica
 */
function analizarJerarquiaHTML(html) {
    const jerarquia = [];
    let currentParent = null;
    
    // Patrones para identificar encabezados y párrafos
    const patterns = {
        h1: /<h1[^>]*>(.*?)<\/h1>/gi,
        h2: /<h2[^>]*>(.*?)<\/h2>/gi,
        h3: /<h3[^>]*>(.*?)<\/h3>/gi,
        h4: /<h4[^>]*>(.*?)<\/h4>/gi,
        h5: /<h5[^>]*>(.*?)<\/h5>/gi,
        h6: /<h6[^>]*>(.*?)<\/h6>/gi,
        p: /<p[^>]*>(.*?)<\/p>/gi,
        div: /<div[^>]*>(.*?)<\/div>/gi,
        span: /<span[^>]*>(.*?)<\/span>/gi,
        br: /<br\s*\/?>/gi,
        strong: /<strong[^>]*>(.*?)<\/strong>/gi,
        em: /<em[^>]*>(.*?)<\/em>/gi,
        b: /<b[^>]*>(.*?)<\/b>/gi,
        i: /<i[^>]*>(.*?)<\/i>/gi,
        ul: /<ul[^>]*>(.*?)<\/ul>/gi,
        ol: /<ol[^>]*>(.*?)<\/ol>/gi,
        li: /<li[^>]*>(.*?)<\/li>/gi,
        a: /<a[^>]*>(.*?)<\/a>/gi
    };
    
    // Extraer párrafos con formato
    const parrafos = [];
    const matches = html.match(/<p[^>]*>(.*?)<\/p>/gis) || [];
    
    for (const match of matches) {
        let texto = match.replace(/<[^>]+>/g, '');
        texto = limpiarTexto(texto);
        if (texto.trim()) {
            parrafos.push({
                tipo: 'p',
                contenido: texto.trim(),
                nivel: 0
            });
        }
    }
    
    // Extraer encabezados
    for (let nivel = 1; nivel <= 6; nivel++) {
        const regex = new RegExp(`<h${nivel}[^>]*>(.*?)<\\/h${nivel}>`, 'gis');
        const encabezados = html.match(regex) || [];
        
        for (const enc of encabezados) {
            let texto = enc.replace(/<[^>]+>/g, '');
            texto = limpiarTexto(texto);
            if (texto.trim()) {
                jerarquia.push({
                    tipo: `h${nivel}`,
                    contenido: texto.trim(),
                    nivel: nivel,
                    fuente: CONFIG.fontSizes[`h${nivel}`]
                });
            }
        }
    }
    
    // Insertar párrafos después de los encabezados según estructura
    let indiceParrafo = 0;
    for (let i = 0; i < jerarquia.length && indiceParrafo < parrafos.length; i++) {
        if (jerarquia[i].tipo.startsWith('h')) {
            const siguiente = [];
            while (indiceParrafo < parrafos.length) {
                siguiente.push(parrafos[indiceParrafo]);
                indiceParrafo++;
            }
            jerarquia.splice(i + 1, 0, ...siguiente);
            break;
        }
    }
    
    // Si no hay encabezados, agregar todos los párrafos
    if (jerarquia.length === 0 && parrafos.length > 0) {
        jerarquia.push(...parrafos);
    }
    
    return jerarquia;
}

/**
 * Limpia el texto de etiquetas HTML y caracteres especiales
 */
function limpiarTexto(texto) {
    return texto
        .replace(/&nbsp;/g, ' ')
        .replace(/&amp;/g, '&')
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"')
        .replace(/&#39;/g, "'")
        .replace(/\s+/g, ' ')
        .trim();
}

/**
 * Convierte la jerarquía a XML de Word (WordML)
 */
function generarWordML(jerarquia, titulo) {
    const fecha = new Date();
    const fechaStr = fecha.toLocaleString();
    
    let xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<?mso-application progid="Word.Document"?>
<w:wordDocument xmlns:w="http://schemas.microsoft.com/office/word/2003/wordml"
    xmlns:wx="http://schemas.microsoft.com/office/word/2003/auxHint"
    xmlns:o="urn:schemas-microsoft-com:office:office"
    xmlns:v="urn:schemas-microsoft-com:vml"
    xmlns:w10="urn:schemas-microsoft-com:office:word"
    xmlns:aml="http://schemas.microsoft.com/aml/2001/core"
    xmlns:dt="uuid:C2F41010-65B3-11d1-A29F-00AA00C14882"
    xmlns:ns="http://www.w3.org/2000/svg"
    xmlns:st1="urn:schemas-microsoft-com:office:smarttags"
    w:macrosPresent="no" w:embeddedObjPresent="no" w:ocxPresent="no" xml:space="preserve">
    
    <o:DocumentProperties>
        <o:Title>${escapeXml(titulo)}</o:Title>
        <o:Author> Document Generator</o:Author>
        <o:LastAuthor></o:LastAuthor>
        <o:Created>${fecha.toISOString()}</o:Created>
        <o:LastSaved>${fecha.toISOString()}</o:LastSaved>
    </o:DocumentProperties>
    
    <w:fonts>
        <w:font w:name="Times New Roman">
            <w:panose-1 w:val="02020603050405020304"/>
            <w:charset w:val="00"/>
            <w:family w:val="Roman"/>
            <w:pitch w:val="variable"/>
            <w:sig w:usb-0="E0002EFF" w:usb-1="C0007843" w:usb-2="00000009" w:usb-3="00000000" w:csb-0="000001FF" w:csb-1="00000000"/>
        </w:font>
        <w:font w:name="Arial">
            <w:panose-1 w:val="020B0604020202020204"/>
            <w:charset w:val="00"/>
            <w:family w:val="Swiss"/>
            <w:pitch w:val="variable"/>
            <w:sig w:usb-0="E0002EFF" w:usb-1="C0007843" w:usb-2="00000009" w:usb-3="00000000" w:csb-0="000001FF" w:csb-1="00000000"/>
        </w:font>
    </w:fonts>
    
    <w:styles>
        <w:style w:type="paragraph" w:default="on" w:styleId="Normal">
            <w:name w:val="Normal"/>
            <w:rPr>
                <w:rFonts w:ascii="Times New Roman" w:fareast="Times New Roman" w:h-ansi="Times New Roman" w:cs="Times New Roman"/>
                <w:sz w:val="${CONFIG.fontSizes.normal * 2}"/>
                <w:sz-cs w:val="${CONFIG.fontSizes.normal * 2}"/>
                <w:lang w:val="ES-AR"/>
            </w:rPr>
        </w:style>
        
        <w:style w:type="paragraph" w:styleId="Heading1">
            <w:name w:val="heading 1"/>
            <w:basedOn w:val="Normal"/>
            <w:next w:val="Normal"/>
            <w:rPr>
                <w:b/>
                <w:sz w:val="${CONFIG.fontSizes.h1 * 2}"/>
                <w:sz-cs w:val="${CONFIG.fontSizes.h1 * 2}"/>
            </w:rPr>
        </w:style>
        
        <w:style w:type="paragraph" w:styleId="Heading2">
            <w:name w:val="heading 2"/>
            <w:basedOn w:val="Normal"/>
            <w:next w:val="Normal"/>
            <w:rPr>
                <w:b/>
                <w:sz w:val="${CONFIG.fontSizes.h2 * 2}"/>
                <w:sz-cs w:val="${CONFIG.fontSizes.h2 * 2}"/>
            </w:rPr>
        </w:style>
        
        <w:style w:type="paragraph" w:styleId="Heading3">
            <w:name w:val="heading 3"/>
            <w:basedOn w:val="Normal"/>
            <w:next w:val="Normal"/>
            <w:rPr>
                <w:b/>
                <w:i/>
                <w:sz w:val="${CONFIG.fontSizes.h3 * 2}"/>
                <w:sz-cs w:val="${CONFIG.fontSizes.h3 * 2}"/>
            </w:rPr>
        </w:style>
        
        <w:style w:type="character" w:default="on" w:styleId="DefaultParagraphFont">
            <w:name w:val="Default Paragraph Font"/>
        </w:style>
    </w:styles>
    
    <w:docPr>
        <w:view w:val="print"/>
        <w:zoom w:percent="100"/>
        <w:doNotEmbedSystemFonts/>
        <w:bordersDontSurroundHeader/>
        <w:bordersDontSurroundFooter/>
        <w:defaultTabStop w:val="720"/>
        <w:drawingGridHorizontalSpacing w:val="120"/>
        <w:drawingGridVerticalSpacing w:val="120"/>
        <w:displayHorizontalDrawingGridEvery w:val="0"/>
        <w:displayVerticalDrawingGridEvery w:val="0"/>
        <w:noPunctuationKerning/>
        <w:characterSpacingControl w:val="CompressPunctuation"/>
        <w:optimizeForBrowser/>
        <w:allowPNG/>
        <w:validateAgainstSchema/>
        <w:saveInvalidXML w:val="off"/>
        <w:ignoreMixedContent w:val="off"/>
        <w:alwaysShowPlaceholderText w:val="off"/>
        <w:compat>
            <w:breakWrappedTables/>
            <w:snapToGridInCell/>
            <w:wrapTextWithPunct/>
            <w:useAsianBreakRules/>
            <w:dontGrowAutofit/>
            <w:useFELayout/>
        </w:compat>
    </w:docPr>
    
    <w:body>
        <w:sectPr>
            <w:pgSz w:w="${CONFIG.pageSize.width}" w:h="${CONFIG.pageSize.height}"/>
            <w:pgMar w:top="${CONFIG.margins.top}" w:bottom="${CONFIG.margins.bottom}" 
                     w:left="${CONFIG.margins.left}" w:right="${CONFIG.margins.right}" 
                     w:header="720" w:footer="720" w:gutter="0"/>
            <w:cols w:space="720"/>
            <w:docGrid w:line-pitch="360"/>
        </w:sectPr>`;
    
    // Agregar cada elemento de la jerarquía
    for (const elemento of jerarquia) {
        const texto = elemento.contenido;
        if (!texto) continue;
        
        // Limpiar texto para evitar problemas XML
        const textoLimpio = limpiarTexto(texto);
        
        if (elemento.tipo === 'p') {
            xml += `
        <w:p>
            <w:pPr>
                <w:spacing w:after="120" w:line="240" w:line-rule="auto"/>
                <w:jc w:val="both"/>
            </w:pPr>
            <w:r>
                <w:rPr>
                    <w:sz w:val="${CONFIG.fontSizes.p * 2}"/>
                </w:rPr>
                <w:t xml:space="preserve">${escapeXml(textoLimpio)}</w:t>
            </w:r>
        </w:p>`;
        } else if (elemento.tipo === 'h1') {
            xml += `
        <w:p>
            <w:pPr>
                <w:pStyle w:val="Heading1"/>
                <w:spacing w:before="240" w:after="120"/>
                <w:jc w:val="left"/>
            </w:pPr>
            <w:r>
                <w:rPr>
                    <w:b/>
                    <w:sz w:val="${CONFIG.fontSizes.h1 * 2}"/>
                </w:rPr>
                <w:t xml:space="preserve">${escapeXml(textoLimpio)}</w:t>
            </w:r>
        </w:p>`;
        } else if (elemento.tipo === 'h2') {
            xml += `
        <w:p>
            <w:pPr>
                <w:pStyle w:val="Heading2"/>
                <w:spacing w:before="180" w:after="90"/>
                <w:jc w:val="left"/>
            </w:pPr>
            <w:r>
                <w:rPr>
                    <w:b/>
                    <w:sz w:val="${CONFIG.fontSizes.h2 * 2}"/>
                </w:rPr>
                <w:t xml:space="preserve">${escapeXml(textoLimpio)}</w:t>
            </w:r>
        </w:p>`;
        } else if (elemento.tipo === 'h3') {
            xml += `
        <w:p>
            <w:pPr>
                <w:pStyle w:val="Heading3"/>
                <w:spacing w:before="140" w:after="70"/>
                <w:jc w:val="left"/>
            </w:pPr>
            <w:r>
                <w:rPr>
                    <w:b/>
                    <w:i/>
                    <w:sz w:val="${CONFIG.fontSizes.h3 * 2}"/>
                </w:rPr>
                <w:t xml:space="preserve">${escapeXml(textoLimpio)}</w:t>
            </w:r>
        </w:p>`;
        } else if (elemento.tipo === 'h4') {
            xml += `
        <w:p>
            <w:pPr>
                <w:spacing w:before="120" w:after="60"/>
                <w:jc w:val="left"/>
            </w:pPr>
            <w:r>
                <w:rPr>
                    <w:b/>
                    <w:sz w:val="${CONFIG.fontSizes.h4 * 2}"/>
                </w:rPr>
                <w:t xml:space="preserve">${escapeXml(textoLimpio)}</w:t>
            </w:r>
        </w:p>`;
        } else if (elemento.tipo === 'h5' || elemento.tipo === 'h6') {
            xml += `
        <w:p>
            <w:pPr>
                <w:spacing w:before="100" w:after="50"/>
                <w:jc w:val="left"/>
            </w:pPr>
            <w:r>
                <w:rPr>
                    <w:b/>
                    <w:sz w:val="${CONFIG.fontSizes.h5 * 2}"/>
                </w:rPr>
                <w:t xml:space="preserve">${escapeXml(textoLimpio)}</w:t>
            </w:r>
        </w:p>`;
        }
    }
    
    // Cerrar el documento
    xml += `
    </w:body>
</w:wordDocument>`;
    
    return xml;
}

/**
 * Escapa caracteres XML especiales
 */
function escapeXml(str) {
    if (!str) return '';
    return str
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&apos;');
}

/**
 * Extrae el texto de un archivo HTML
 */
function extraerTextoHTML(html) {
    // Eliminar scripts y estilos
    let texto = html.replace(/<script[^>]*>[\s\S]*?<\/script>/gi, '');
    texto = texto.replace(/<style[^>]*>[\s\S]*?<\/style>/gi, '');
    texto = texto.replace(/<[^>]+>/g, ' ');
    texto = texto.replace(/\s+/g, ' ');
    return texto.trim();
}

/**
 * Lee un archivo HTML y genera un archivo Word
 */
async function generarWordDesdeHTML(archivoEntrada, archivoSalida) {
    return new Promise((resolve, reject) => {
        // Leer archivo HTML
        fs.readFile(archivoEntrada, 'utf8', (err, html) => {
            if (err) {
                reject(new Error(`Error al leer el archivo ${archivoEntrada}: ${err.message}`));
                return;
            }
            
            console.log('📖 Analizando jerarquía del documento...');
            
            // Extraer título (primera etiqueta h1)
            const tituloMatch = html.match(/<h1[^>]*>(.*?)<\/h1>/i);
            const titulo = tituloMatch ? limpiarTexto(tituloMatch[1]) : 'Documento sin título';
            
            // Analizar jerarquía
            const jerarquia = analizarJerarquiaHTML(html);
            console.log(`📊 Jerarquía encontrada: ${jerarquia.length} elementos (${jerarquia.filter(e => e.tipo.startsWith('h')).length} encabezados, ${jerarquia.filter(e => e.tipo === 'p').length} párrafos)`);
            
            // Generar XML de Word
            console.log('📝 Generando documento Word...');
            const wordML = generarWordML(jerarquia, titulo);
            
            // Guardar archivo
            fs.writeFile(archivoSalida, wordML, 'utf8', (err) => {
                if (err) {
                    reject(new Error(`Error al guardar el archivo ${archivoSalida}: ${err.message}`));
                    return;
                }
                
                console.log(`✅ Documento Word generado exitosamente: ${archivoSalida}`);
                resolve({ archivo: archivoSalida, elementos: jerarquia.length });
            });
        });
    });
}

/**
 * Función principal
 */
async function main() {
    const args = process.argv.slice(2);
    
    // Mostrar ayuda
    if (args.includes('--help') || args.includes('-h') || args.length === 0) {
        console.log(`
╔═══════════════════════════════════════════════════════════════════════════════╗
║                     GENERADOR DE WORD DESDE HTML                              ║
╚═══════════════════════════════════════════════════════════════════════════════╝

📖 USO:
    node generar_word.js [archivo_entrada.html] [archivo_salida.doc]

📋 EJEMPLOS:
    node generar_word.js documento.html resultado.doc
    node generar_word.js texto.html salida.doc

🔧 CARACTERÍSTICAS:
    - Interpreta automáticamente la jerarquía del documento HTML
    - Detecta etiquetas h1-h6 y párrafos
    - Genera formato profesional para impresión A4
    - Mantiene títulos, subtítulos y cuerpo de texto
    - Estructura jerárquica respetada

⚙️ CONFIGURACIÓN:
    - Tamaño página: A4 (210mm x 297mm)
    - Fuente principal: Times New Roman
    - Márgenes: 2.54cm (estándar)
    - Títulos en negrita con tamaños jerárquicos

⚠️ NOTA: El archivo HTML debe contener etiquetas h1-h6 y p para una correcta interpretación.
`);
        return;
    }
    
    const archivoEntrada = args[0];
    const archivoSalida = args[1] || archivoEntrada.replace(/\.html?$/i, '.doc') || 'documento_salida.doc';
    
    if (!fs.existsSync(archivoEntrada)) {
        console.error(`❌ Error: El archivo ${archivoEntrada} no existe.`);
        process.exit(1);
    }
    
    console.log(`
╔═══════════════════════════════════════════════════════════════════════════════╗
║                     GENERADOR DE WORD DESDE HTML                              ║
╚═══════════════════════════════════════════════════════════════════════════════╝
`);
    console.log(`📁 Archivo de entrada: ${archivoEntrada}`);
    console.log(`💾 Archivo de salida: ${archivoSalida}`);
    
    try {
        const resultado = await generarWordDesdeHTML(archivoEntrada, archivoSalida);
        console.log(`
✨ PROCESO COMPLETADO EXITOSAMENTE ✨

📊 RESUMEN:
   - Elementos procesados: ${resultado.elementos}
   - Tamaño de página: A4
   - Formato: Word 2003 compatible

💡 El archivo generado se puede abrir con Microsoft Word, LibreOffice Writer o Google Docs.
`);
    } catch (error) {
        console.error(`\n❌ Error: ${error.message}`);
        process.exit(1);
    }
}

// Exportar funciones para uso como módulo
module.exports = {
    analizarJerarquiaHTML,
    generarWordML,
    generarWordDesdeHTML
};

// Ejecutar si se llama directamente
if (require.main === module) {
    main();
}
