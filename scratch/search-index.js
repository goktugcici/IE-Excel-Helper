const fs = require('fs');
const path = require('path');

const indexHtml = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');

// Find all occurrences of calc-sel-btn
const regex = /<button class="calc-sel-btn[^"]*"[^>]*>([\s\S]*?)<\/button>/g;
let match;
console.log('--- Registered Calculator Buttons ---');
while ((match = regex.exec(indexHtml)) !== null) {
    const content = match[1];
    const dataCalc = match[0].match(/data-calc="([^"]*)"/);
    const title = content.match(/class="calc-btn-title">([^<]*)</);
    console.log(`Calc: ${dataCalc ? dataCalc[1] : 'unknown'} | Title: ${title ? title[1].trim() : 'unknown'}`);
}
