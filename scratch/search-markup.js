const fs = require('fs');
const path = require('path');

const indexHtml = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');

// Find advanced-lookup nav-item
const start = indexHtml.indexOf('data-tab="advanced-lookup"');
if (start !== -1) {
    // Look back to find the start of the button tag
    const btnStart = indexHtml.lastIndexOf('<button', start);
    // Look forward to find the end of the button tag
    const btnEnd = indexHtml.indexOf('</button>', start) + 9;
    console.log('--- Nav Item Markup ---');
    console.log(indexHtml.substring(btnStart, btnEnd + 300));
} else {
    console.log('advanced-lookup not found');
}
