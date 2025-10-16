// ============================================================================
// FILE: extractTemplate.js
// PURPOSE: Reference Word file ko extract karta hai aur template folder me 
//          saari required files save karta hai (SIRF EK BAAR RUN KARNA HAI)
// ============================================================================

const AdmZip = require('adm-zip');
const fs = require('fs');
const path = require('path');

console.log('\n🚀 Starting Template Extraction...\n');

// Template reference file ka path
const REFERENCE_DOCX = './template-reference.docx';
const TEMPLATE_DIR = './template';

// Check karo ki reference file exist karti hai
if (!fs.existsSync(REFERENCE_DOCX)) {
    console.error('❌ ERROR: template-reference.docx file nahi mili!');
    console.error('   Pehle announcement-17.docx ko template-reference.docx naam se copy karo');
    process.exit(1);
}

// Template directory create karo (agar already hai toh pehle delete karo)
if (fs.existsSync(TEMPLATE_DIR)) {
    console.log('📁 Purani template folder delete kar rahe hain...');
    fs.rmSync(TEMPLATE_DIR, { recursive: true });
}

fs.mkdirSync(TEMPLATE_DIR);
console.log('📁 Nayi template folder bana di\n');

// DOCX file ko unzip karo
console.log('📦 Word file ko extract kar rahe hain...');
const zip = new AdmZip(REFERENCE_DOCX);

// Saare files ko template folder me extract karo
zip.extractAllTo(TEMPLATE_DIR, true);

console.log('✅ Template successfully extract ho gaya!\n');

// Check karo ki important files extract hui ya nahi
const importantFiles = [
    'word/styles.xml',
    'word/fontTable.xml',
    'word/settings.xml',
    'word/_rels/document.xml.rels',
    'word/media/image1.png',
    '[Content_Types].xml',
    '_rels/.rels'
];

console.log('✓ Checking important files:\n');
let allFilesExist = true;

importantFiles.forEach(file => {
    const filePath = path.join(TEMPLATE_DIR, file);
    const exists = fs.existsSync(filePath);
    const status = exists ? '✅' : '❌';
    console.log(`  ${status} ${file}`);
    if (!exists) allFilesExist = false;
});

if (allFilesExist) {
    console.log('\n🎉 Sab files successfully extract ho gayi!');
    console.log('\n📝 Ab tum converter.js use kar sakte ho HTML to DOCX conversion ke liye\n');
} else {
    console.log('\n⚠️  Warning: Kuch files missing hain, check karo reference file sahi hai ya nahi\n');
}
