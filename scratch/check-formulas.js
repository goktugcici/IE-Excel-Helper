const fs = require('fs');
const path = require('path');

// Read i18n.js
const i18nPath = path.join(__dirname, '..', 'src', 'renderer', 'i18n.js');
let i18nCode = fs.readFileSync(i18nPath, 'utf8');
// Extract formulaTranslations array using regex or evaluating it in sandbox
const startIdx = i18nCode.indexOf('formulaTranslations: [');
const endIdx = i18nCode.indexOf('],', startIdx);
const arrayContent = i18nCode.slice(startIdx + 'formulaTranslations: ['.length, endIdx);

// Parse the entries
const translations = [];
const lines = arrayContent.split('\n');
lines.forEach(line => {
    const match = line.match(/\{\s*tr:\s*['"]([^'"]+)['"]\s*,\s*en:\s*['"]([^'"]+)['"]\s*\}/);
    if (match) {
        translations.push({ tr: match[1], en: match[2] });
    }
});

// Read dictionary-data.js
const dictPath = path.join(__dirname, '..', 'src', 'renderer', 'data', 'dictionary-data.js');
let dictCode = fs.readFileSync(dictPath, 'utf8');
const dictStart = dictCode.indexOf('[');
const dictEnd = dictCode.lastIndexOf(']');
const dictArrayCode = dictCode.slice(dictStart, dictEnd + 1);

// Safely evaluate or parse the dictionary array
// We can mock the environment to evaluate it
let dictionaryData = [];
try {
    dictionaryData = eval(dictArrayCode);
} catch (e) {
    console.error('Error parsing dictionary array:', e);
}

console.log(`Loaded ${translations.length} translations from i18n.js`);
console.log(`Loaded ${dictionaryData.length} entries from dictionary-data.js`);

const dictTrs = new Set(dictionaryData.map(d => d.tr));
const dictEns = new Set(dictionaryData.map(d => d.en));

console.log('\n--- Translations in i18n.js but MISSING in dictionary-data.js ---');
const missing = [];
translations.forEach(t => {
    if (!dictTrs.has(t.tr) && !dictEns.has(t.en)) {
        missing.push(t);
        console.log(`TR: ${t.tr} ↔ EN: ${t.en}`);
    }
});

console.log(`\nTotal missing: ${missing.length}`);
