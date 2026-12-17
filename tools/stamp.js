// Adds ?v=<version> to the page's CSS and script links so browsers always load the newest copy
// after an update (GitHub Pages lets browsers cache files for 10 minutes).
const fs = require('fs'), path = require('path');
const file = path.join(__dirname, '..', 'index.html');
const v = process.argv[2] || new Date().toISOString().replace(/\D/g, '').slice(0, 12);
let html = fs.readFileSync(file, 'utf8');
html = html.replace(/(href="styles\.css|src="(?:vendor\/xlsx\.full\.min|decrypt|forms|combine|nextperiod|checker|app)\.js)(\?v=[^"]*)?"/g, (m, a) => a + '?v=' + v + '"');
fs.writeFileSync(file, html);
console.log('stamped', v);
