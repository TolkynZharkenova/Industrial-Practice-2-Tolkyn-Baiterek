const fs = require('fs');
const path = require('path');

const sourceIcon = path.join(__dirname, '..', 'icons', 'oneC.svg');
const distIcons = path.join(__dirname, '..', 'dist', 'icons');
const nodeIcon = path.join(__dirname, '..', 'dist', 'nodes', 'oneC.svg');

fs.mkdirSync(distIcons, { recursive: true });
fs.copyFileSync(sourceIcon, path.join(distIcons, 'oneC.svg'));
fs.copyFileSync(sourceIcon, nodeIcon);
