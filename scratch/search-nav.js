const fs = require('fs');
const path = require('path');

const indexHtml = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');

// Find all occurrences of nav-item
const regex = /<button class="nav-item[^"]*"[^>]*>([\s\S]*?)<\/button>/g;
let match;
console.log('--- Sidebar Nav Items ---');
while ((match = regex.exec(indexHtml)) !== null) {
    const content = match[1];
    const dataTab = match[0].match(/data-tab="([^"]*)"/);
    const span = content.match(/<span[^>]*>([^<]*)<\/span>/);
    console.log(`Tab: ${dataTab ? dataTab[1] : 'unknown'} | Label: ${span ? span[1].trim() : 'unknown'}`);
}
