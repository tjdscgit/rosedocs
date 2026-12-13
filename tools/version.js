// Writes version.json, which the PC app reads to update itself. Run after bumping VERSION in sw.js:
//   node tools/version.js            (minDesktop stays as it is)
//   node tools/version.js 1.5.0      (PC app older than 1.5.0 is told to get a new installer instead)
const fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..');
const version = /VERSION = 'rosedocs-([\d.]+)'/.exec(fs.readFileSync(path.join(root, 'sw.js'), 'utf8'))[1];
let old = {}; try { old = JSON.parse(fs.readFileSync(path.join(root, 'version.json'), 'utf8')); } catch (e) {}
const walk = d => fs.readdirSync(path.join(root, d)).flatMap(f => fs.statSync(path.join(root, d, f)).isDirectory() ? walk(d + '/' + f) : [d + '/' + f]);
const files = ['index.html', 'manifest.webmanifest', ...walk('css'), ...walk('js'), ...walk('icons')];
const out = { version, minDesktop: process.argv[2] || old.minDesktop || version, files };
fs.writeFileSync(path.join(root, 'version.json'), JSON.stringify(out, null, 2) + '\n');
console.log(out.version, 'minDesktop', out.minDesktop, files.length, 'files');
