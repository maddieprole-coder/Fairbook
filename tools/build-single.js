// Builds dist/payroll-check.html: the whole app in one file (styles, scripts and demo workbooks inside),
// so it works when double-clicked, emailed or opened from anywhere.
const fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..');
const rd = (f) => fs.readFileSync(path.join(root, f), 'utf8');
const js = (f) => rd(f).replace(/<\/script/gi, '<\\/script');
let html = rd('index.html');
const samples = {};
fs.readdirSync(path.join(root, 'samples')).filter((f) => /^demo-.*\.xlsx$/.test(f))
  .forEach((f) => { samples[f] = fs.readFileSync(path.join(root, 'samples', f)).toString('base64'); });
html = html.replace(/<link rel="stylesheet" href="styles\.css(\?v=[^"]*)?">/, () => '<style>\n' + rd('styles.css') + '\n</style>');
html = html.replace(/<script src="vendor\/xlsx\.full\.min\.js(\?v=[^"]*)?"><\/script>/, () => '<script>\n' + js('vendor/xlsx.full.min.js') + '\n</script>');
html = html.replace(/<script src="decrypt\.js(\?v=[^"]*)?"><\/script>/, () => '<script>\n' + js('decrypt.js') + '\n</script>');
html = html.replace(/<script src="forms\.js(\?v=[^"]*)?"><\/script>/, () => '<script>\n' + js('forms.js') + '\n</script>\n' +
  // PDF libraries, loaded only when a holiday form is dropped
  ['vendor/pdfjs/pdf.min.js', 'vendor/pdfjs/pdf.worker.min.js', 'vendor/pdf-lib.min.js', 'vendor/docx/jszip.min.js', 'vendor/docx/docx-preview.min.js', 'vendor/docx/html2canvas.min.js']
    .map((f) => '<script type="text/plain" data-lib="' + f + '">\n' + js(f) + '\n</script>').join('\n'));
html = html.replace(/<script src="combine\.js(\?v=[^"]*)?"><\/script>/, () => '<script>\n' + js('combine.js') + '\n</script>\n' +
  // the styled Excel writer, loaded only when a combined workbook is downloaded
  '<script type="text/plain" data-lib="vendor/xlsx-style/xlsx-style.min.js">\n' + js('vendor/xlsx-style/xlsx-style.min.js') + '\n</script>');
html = html.replace(/<script src="nextperiod\.js(\?v=[^"]*)?"><\/script>/, () => '<script>\n' + js('nextperiod.js') + '\n</script>');
html = html.replace(/<script src="checker\.js(\?v=[^"]*)?"><\/script>/, () => '<script>window.PC_SAMPLES = ' + JSON.stringify(samples) + ';</script>\n<script>\n' + js('checker.js') + '\n</script>');
html = html.replace(/<script src="app\.js(\?v=[^"]*)?"><\/script>/, () => '<script>\n' + js('app.js') + '\n</script>');
if (/<script src=|href="styles\.css"/.test(html)) throw new Error('an external file is still referenced');
fs.mkdirSync(path.join(root, 'dist'), { recursive: true });
fs.writeFileSync(path.join(root, 'dist', 'payroll-check.html'), html);
console.log('dist/payroll-check.html', Math.round(html.length / 1024) + ' KB');
