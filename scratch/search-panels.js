const fs = require('fs');
const path = require('path');

const indexHtml = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');

// Find a tab panel container end or start
const start = indexHtml.indexOf('id="tab-advanced-lookup"');
if (start !== -1) {
    const nextPanelStart = indexHtml.indexOf('id="tab-ie-calcs"', start);
    console.log('--- Panel Markup ---');
    console.log(indexHtml.substring(start, start + 300));
    console.log('--- End of tab-advanced-lookup ---');
    // Look back from nextPanelStart to find the closing div of tab-advanced-lookup
    const closingDiv = indexHtml.lastIndexOf('</div>', nextPanelStart);
    console.log(indexHtml.substring(closingDiv - 200, nextPanelStart + 200));
} else {
    console.log('tab-advanced-lookup panel not found');
}
