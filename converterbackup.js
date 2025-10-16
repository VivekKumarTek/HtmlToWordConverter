// ============================================================================
// FILE: converter.js - COMPLETELY FIXED VERSION
// FIXES: Font sizes, bold, centering, signature parsing, all alignment issues
// ============================================================================

const AdmZip = require('adm-zip');
const fs = require('fs');
const path = require('path');

// ============================================================================
// HELPER FUNCTIONS
// ============================================================================

// Parse HTML and extract font size dynamically
function extractFontSize(htmlContent) {
    // Extract font-size from the main template div
    const fontSizeMatch = htmlContent.match(/font-size:\s*(\d+)pt/);
    if (fontSizeMatch) {
        const ptSize = parseInt(fontSizeMatch[1]);
        // Word uses half-points, so 16pt = 32
        return ptSize * 2;
    }
    return 32; // default 16pt
}

// HTML ko parse karke data extract karta hai
function parseHTML(htmlContent) {
    console.log('📄 HTML parsing...');
    
    // Extract font size
    const fontSize = extractFontSize(htmlContent);
    
    // Extract first heading (without id, first <p> in header)
    const firstHeadingMatch = htmlContent.match(/<p style="font-size[^>]*>([^<]+)<\/p>/);
    const firstHeading = firstHeadingMatch ? firstHeadingMatch[1].trim() : '';
    
    // Extract announcement-by (if exists with id)
    const announcementByMatch = htmlContent.match(/id="announcement-by"[^>]*>([^<]+)</);
    const announcementBy = announcementByMatch ? announcementByMatch[1].trim() : firstHeading;
    
    // Extract title (second paragraph or id="title")
    const titleMatch = htmlContent.match(/id="title"[^>]*>([^<]+)</);
    if (!titleMatch) {
        // Try to get second paragraph
        const allHeadings = htmlContent.match(/<p style="font-size[^>]*>([^<]+)<\/p>/g);
        const title = allHeadings && allHeadings.length > 1 ? 
                     allHeadings[1].replace(/<[^>]*>/g, '').trim() : '';
    }
    const title = titleMatch ? titleMatch[1].trim() : 
                 (() => {
                     const allHeadings = htmlContent.match(/<p style="font-size[^>]*>([^<]+)<\/p>/g);
                     return allHeadings && allHeadings.length > 1 ? 
                            allHeadings[1].replace(/<[^>]*>/g, '').trim() : '';
                 })();
    
    // Extract body paragraphs
    const bodyRegex = /<div style="text-indent: 2\.5cm[^"]*">([^<]+)<\/div>/g;
    const bodyParagraphs = [];
    let match;
    while ((match = bodyRegex.exec(htmlContent)) !== null) {
        bodyParagraphs.push(match[1].trim());
    }
    
    // Extract date
    const dateMatch = htmlContent.match(/<p style="text-indent: 5\.5cm[^"]*">([^<]+)<\/p>/);
    const date = dateMatch ? dateMatch[1].trim() : '';
    
    // Extract signature section - FIXED to handle multiple lines
    const signatureSection = htmlContent.match(/<!-- Signature Section -->[\s\S]*?<\/div>\s*<\/div>/);
    const signatureLines = [];
    
    if (signatureSection) {
        // Extract name in parentheses
        const nameMatch = signatureSection[0].match(/<p[^>]*>\(([^)]+)\)<\/p>/);
        if (nameMatch) {
            signatureLines.push(nameMatch[1].trim());
        }
        
        // Extract all other divs in signature section
        const divMatches = signatureSection[0].matchAll(/<div[^>]*>([^<]+)<\/div>/g);
        for (const divMatch of divMatches) {
            signatureLines.push(divMatch[1].trim());
        }
    }
    
    console.log('✅ HTML parsed successfully');
    console.log(`   Font size detected: ${fontSize} half-points (${fontSize/2}pt)`);
    console.log(`   Signature lines: ${signatureLines.length}`);
    
    return {
        announcementBy,
        title,
        bodyParagraphs,
        date,
        signatureLines,
        fontSize
    };
}

// XML special characters ko escape karta hai
function escapeXml(text) {
    return text
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&apos;');
}

// Word XML document generate karta hai
function generateDocumentXML(data) {
    console.log('🔨 Generating Word XML...');
    
    const { announcementBy, title, bodyParagraphs, date, signatureLines, fontSize } = data;
    
    // XML namespaces
    const xmlHeader = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" 
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" 
            xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" 
            xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" 
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
            xmlns:v="urn:schemas-microsoft-com:vml"
            mc:Ignorable="w14">
<w:body>`;

    // 1. IMAGE PARAGRAPH (Garuda logo)
    const imageParagraph = `
<w:p>
    <w:pPr>
        <w:jc w:val="center"/>
    </w:pPr>
    <w:r>
        <w:rPr/>
        <w:drawing>
            <wp:inline distT="0" distB="0" distL="0" distR="0">
                <wp:extent cx="881856" cy="962025"/>
                <wp:effectExtent l="0" t="0" r="0" b="0"/>
                <wp:docPr id="1" name="Image 1" descr="ตราคุฑ"/>
                <wp:cNvGraphicFramePr>
                    <a:graphicFrameLocks/>
                </wp:cNvGraphicFramePr>
                <a:graphic>
                    <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                        <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                            <pic:nvPicPr>
                                <pic:cNvPr id="1" name="Image 1" descr="ตราคุฑ"/>
                                <pic:cNvPicPr/>
                            </pic:nvPicPr>
                            <pic:blipFill>
                                <a:blip r:embed="rId5" cstate="print"/>
                                <a:stretch>
                                    <a:fillRect/>
                                </a:stretch>
                            </pic:blipFill>
                            <pic:spPr>
                                <a:xfrm>
                                    <a:off x="0" y="0"/>
                                    <a:ext cx="881856" cy="962025"/>
                                </a:xfrm>
                                <a:prstGeom prst="rect">
                                    <a:avLst/>
                                </a:prstGeom>
                            </pic:spPr>
                        </pic:pic>
                    </a:graphicData>
                </a:graphic>
            </wp:inline>
        </w:drawing>
    </w:r>
</w:p>`;

    // 2. ANNOUNCEMENT-BY PARAGRAPH (centered, bold, correct font size)
    const announcementByParagraph = `
<w:p>
    <w:pPr>
        <w:spacing w:before="156"/>
        <w:jc w:val="center"/>
    </w:pPr>
    <w:r>
        <w:rPr>
            <w:b/>
            <w:bCs/>
            <w:sz w:val="${fontSize}"/>
            <w:szCs w:val="${fontSize}"/>
        </w:rPr>
        <w:t>${escapeXml(announcementBy)}</w:t>
    </w:r>
</w:p>`;

    // 3. TITLE PARAGRAPH (centered, bold, correct font size)
    const titleParagraph = `
<w:p>
    <w:pPr>
        <w:spacing w:before="107"/>
        <w:jc w:val="center"/>
    </w:pPr>
    <w:r>
        <w:rPr>
            <w:b/>
            <w:bCs/>
            <w:sz w:val="${fontSize}"/>
            <w:szCs w:val="${fontSize}"/>
        </w:rPr>
        <w:t>${escapeXml(title)}</w:t>
    </w:r>
</w:p>`;

    // 4. HORIZONTAL LINE - FIXED using table with border (properly centered)
    const horizontalLine = `
<w:p>
    <w:pPr>
        <w:spacing w:before="100" w:after="100"/>
        <w:jc w:val="center"/>
    </w:pPr>
</w:p>
<w:tbl>
    <w:tblPr>
        <w:tblW w:w="2500" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
            <w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>
        </w:tblBorders>
    </w:tblPr>
    <w:tr>
        <w:tc>
            <w:tcPr>
                <w:tcW w:w="2500" w:type="dxa"/>
                <w:tcBorders>
                    <w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>
                </w:tcBorders>
            </w:tcPr>
            <w:p>
                <w:pPr>
                    <w:spacing w:line="1" w:lineRule="exact"/>
                </w:pPr>
            </w:p>
        </w:tc>
    </w:tr>
</w:tbl>`;

    // Empty paragraph for spacing
    const emptyParagraph = '<w:p><w:pPr><w:spacing w:before="63"/></w:pPr></w:p>';

    // 5. BODY PARAGRAPHS (with text-indent and correct font size)
    let bodyParagraphsXML = '';
    bodyParagraphs.forEach((para, index) => {
        const spacingBefore = index === 0 ? '295' : '196';
        bodyParagraphsXML += `
<w:p>
    <w:pPr>
        <w:pStyle w:val="BodyText"/>
        <w:spacing w:line="295" w:lineRule="auto" w:before="${spacingBefore}"/>
        <w:ind w:left="128" w:firstLine="1080"/>
    </w:pPr>
    <w:r>
        <w:rPr>
            <w:sz w:val="${fontSize}"/>
            <w:szCs w:val="${fontSize}"/>
        </w:rPr>
        <w:t xml:space="preserve">${escapeXml(para)}</w:t>
    </w:r>
</w:p>`;
    });

    // 6. DATE PARAGRAPH (correct font size)
    const dateParagraph = `
<w:p>
    <w:pPr>
        <w:pStyle w:val="BodyText"/>
        <w:spacing w:before="112"/>
        <w:ind w:left="2504"/>
    </w:pPr>
    <w:r>
        <w:rPr>
            <w:sz w:val="${fontSize}"/>
            <w:szCs w:val="${fontSize}"/>
        </w:rPr>
        <w:t>${escapeXml(date)}</w:t>
    </w:r>
</w:p>`;

    // Empty paragraphs for spacing
    const emptyParagraphs = `
<w:p><w:pPr><w:pStyle w:val="BodyText"/></w:pPr></w:p>
<w:p><w:pPr><w:pStyle w:val="BodyText"/></w:pPr></w:p>
<w:p><w:pPr><w:pStyle w:val="BodyText"/><w:spacing w:before="277"/></w:pPr></w:p>`;

    // 7. SIGNATURE PARAGRAPHS - FIXED to handle multiple lines
    let signatureParagraphsXML = '';
    signatureLines.forEach((line, index) => {
        const lineText = index === 0 ? `(${escapeXml(line)})` : escapeXml(line);
        signatureParagraphsXML += `
<w:p>
    <w:pPr>
        <w:pStyle w:val="BodyText"/>
        <w:ind w:left="3621" w:right="2245"/>
        <w:jc w:val="center"/>
    </w:pPr>
    <w:r>
        <w:rPr>
            <w:sz w:val="${fontSize}"/>
            <w:szCs w:val="${fontSize}"/>
        </w:rPr>
        <w:t>${lineText}</w:t>
    </w:r>
</w:p>`;
    });

    // Page settings
    const pageSettings = `
<w:sectPr>
    <w:pgSz w:w="11920" w:h="16840"/>
    <w:pgMar w:top="1580" w:bottom="280" w:left="1559" w:right="1133"/>
</w:sectPr>`;

    // Combine all parts
    const documentXML = xmlHeader + 
                       imageParagraph +
                       announcementByParagraph +
                       titleParagraph +
                       horizontalLine +
                       emptyParagraph +
                       bodyParagraphsXML +
                       dateParagraph +
                       emptyParagraphs +
                       signatureParagraphsXML +
                       pageSettings +
                       '</w:body></w:document>';
    
    console.log('✅ Word XML generated');
    
    return documentXML;
}

// DOCX file create karta hai
function createDocx(documentXML, templateDir, outputPath) {
    console.log('📦 Creating DOCX file...');
    
    const zip = new AdmZip();
    const templateFiles = getAllFiles(templateDir);
    
    templateFiles.forEach(file => {
        const relativePath = path.relative(templateDir, file);
        
        if (relativePath === 'word/document.xml' || relativePath === 'word\\document.xml') {
            return;
        }
        
        const fileContent = fs.readFileSync(file);
        zip.addFile(relativePath.replace(/\\/g, '/'), fileContent);
    });
    
    zip.addFile('word/document.xml', Buffer.from(documentXML, 'utf8'));
    
    const outputDir = path.dirname(outputPath);
    if (!fs.existsSync(outputDir)) {
        fs.mkdirSync(outputDir, { recursive: true });
    }
    
    zip.writeZip(outputPath);
    
    console.log('✅ DOCX file created successfully!');
}

function getAllFiles(dirPath, arrayOfFiles = []) {
    const files = fs.readdirSync(dirPath);
    
    files.forEach(file => {
        const filePath = path.join(dirPath, file);
        if (fs.statSync(filePath).isDirectory()) {
            arrayOfFiles = getAllFiles(filePath, arrayOfFiles);
        } else {
            arrayOfFiles.push(filePath);
        }
    });
    
    return arrayOfFiles;
}

// ============================================================================
// MAIN FUNCTION
// ============================================================================

function main() {
    console.log('\n' + '='.repeat(80));
    console.log('     HTML TO WORD DOCX CONVERTER - FULLY FIXED VERSION');
    console.log('='.repeat(80) + '\n');
    
    const args = process.argv.slice(2);
    
    if (args.length < 2) {
        console.error('❌ ERROR: Arguments missing!');
        console.error('\nUsage: node converter.js <input-html-file> <output-docx-file>');
        console.error('Example: node converter.js input/announcement.html output/result.docx\n');
        process.exit(1);
    }
    
    const inputHtmlPath = args[0];
    const outputDocxPath = args[1];
    const templateDir = './template';
    
    if (!fs.existsSync(inputHtmlPath)) {
        console.error(`❌ ERROR: Input file not found: ${inputHtmlPath}\n`);
        process.exit(1);
    }
    
    if (!fs.existsSync(templateDir)) {
        console.error('❌ ERROR: Template directory not found!');
        console.error('   Pehle "node extractTemplate.js" run karo\n');
        process.exit(1);
    }
    
    console.log(`📂 Input:  ${inputHtmlPath}`);
    console.log(`📂 Output: ${outputDocxPath}\n`);
    
    try {
        const htmlContent = fs.readFileSync(inputHtmlPath, 'utf8');
        const parsedData = parseHTML(htmlContent);
        const documentXML = generateDocumentXML(parsedData);
        createDocx(documentXML, templateDir, outputDocxPath);
        
        console.log('\n' + '='.repeat(80));
        console.log('🎉 CONVERSION SUCCESSFUL!');
        console.log('='.repeat(80));
        console.log(`\n✅ Output file: ${outputDocxPath}\n`);
        
    } catch (error) {
        console.error('\n❌ ERROR during conversion:');
        console.error(error.message);
        console.error(error.stack);
        process.exit(1);
    }
}

main();
