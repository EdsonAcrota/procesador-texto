/* Copia las plantillas .docx de esta carpeta dentro del programa, que funciona sin servidor y no puede leer archivos sueltos.
   Uso, después de cambiar una plantilla en Word:  node plantillas/incrustar.js */
const fs = require('fs'), path = require('path');
const files = { uni: 'informe-uni.docx' };
const body = Object.entries(files).map(([id, f]) => "    " + id + ": '" + fs.readFileSync(path.join(__dirname, f)).toString('base64') + "',").join('\n');
fs.writeFileSync(path.join(__dirname, '..', 'js', 'io', 'templates.js'), `/* Plantillas de Word incluidas. Archivo generado por plantillas/incrustar.js a partir de los .docx de esa carpeta. */
(function (root) {
  'use strict';
  const FILES = {
${body}
  };
  root.PT.templateBytes = (id) => Uint8Array.from(atob(FILES[id]), (c) => c.charCodeAt(0)).buffer;
})(typeof window !== 'undefined' ? window : globalThis);
`);
