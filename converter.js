// ============================================================================
// FILE: converter.js - FINAL PRODUCTION VERSION
// Based on exact reference document.xml structure
// ============================================================================

const AdmZip = require('adm-zip');
const fs = require('fs');
const path = require('path');

// ============================================================================
// HELPER FUNCTIONS
// ============================================================================

function parseHTML(htmlContent) {
    console.log('📄 HTML parsing...');
    
    // Extract font size from main div
    const fontSizeMatch = htmlContent.match(/font-size:\s*(\d+)pt/);
    const fontSize = fontSizeMatch ? parseInt(fontSizeMatch[1]) : 16;
    
    // Extract first heading
    const firstHeadingMatch = htmlContent.match(/<p[^>]*bold[^>]*>([^<]+)<\/p>/);
    let announcementBy = '';
    let title = '';
    
    // Try to get both headings
    const allBoldParagraphs = htmlContent.match(/<p[^>]*bold[^>]*>([^<]+)<\/p>/g);
    if (allBoldParagraphs && allBoldParagraphs.length >= 2) {
        announcementBy = allBoldParagraphs[0].replace(/<[^>]*>/g, '').trim();
        title = allBoldParagraphs[1].replace(/<[^>]*>/g, '').trim();
    } else if (allBoldParagraphs && allBoldParagraphs.length === 1) {
        // If only one bold paragraph, check for id
        const byMatch = htmlContent.match(/id="announcement-by"[^>]*>([^<]+)</);
        const titleMatch = htmlContent.match(/id="title"[^>]*>([^<]+)</);
        announcementBy = byMatch ? byMatch[1].trim() : allBoldParagraphs[0].replace(/<[^>]*>/g, '').trim();
        title = titleMatch ? titleMatch[1].trim() : '';
    }
    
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
    
    // Extract signature lines
    const signatureSection = htmlContent.match(/<!-- Signature Section -->[\s\S]*?<\/div>\s*<\/div>/);
    const signatureLines = [];
    
    if (signatureSection) {
        const nameMatch = signatureSection[0].match(/<p[^>]*>\(([^)]+)\)<\/p>/);
        if (nameMatch) signatureLines.push(nameMatch[1].trim());
        
        const divMatches = signatureSection[0].matchAll(/<div[^>]*>([^<]+)<\/div>/g);
        for (const divMatch of divMatches) {
            signatureLines.push(divMatch[1].trim());
        }
    }
    
    console.log(`✅ Parsed: Font=${fontSize}pt, Bodies=${bodyParagraphs.length}, Sigs=${signatureLines.length}`);
    
    return { announcementBy, title, bodyParagraphs, date, signatureLines, fontSize };
}

function escapeXml(text) {
    return text
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&apos;');
}

function generateDocumentXML(data) {
    console.log('🔨 Generating Word XML...');
    
    const { announcementBy, title, bodyParagraphs, date, signatureLines, fontSize } = data;
    
    // Calculate Word font size (half-points)
    const wordFontSize = fontSize * 2;
    
    const xmlHeader = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" 
            xmlns:ve="http://schemas.openxmlformats.org/markup-compatibility/2006"
            xmlns:o="urn:schemas-microsoft-com:office:office"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" 
            xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
            xmlns:v="urn:schemas-microsoft-com:vml"
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:w10="urn:schemas-microsoft-com:office:word"
            xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" 
            xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
            xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
            xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
            xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" 
            mc:Ignorable="w14" xml:space="preserve">
<w:body>`;

    // 1. IMAGE PARAGRAPH
    const imageParagraph = `
<w:p>
    <w:pPr>
        <w:pStyle w:val="BodyText"/>
        <w:ind w:left="3976"/>
        <w:rPr>
            <w:rFonts w:ascii="Times New Roman"/>
            <w:sz w:val="20"/>
        </w:rPr>
    </w:pPr>
    <w:r>
        <w:rPr>
            <w:rFonts w:ascii="Times New Roman"/>
            <w:sz w:val="20"/>
        </w:rPr>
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
                        <pic:pic>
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
    <w:r>
        <w:rPr>
            <w:rFonts w:ascii="Times New Roman"/>
            <w:sz w:val="20"/>
        </w:rPr>
    </w:r>
</w:p>`;

    // 2. ANNOUNCEMENT BY (centered, bold)
    const announcementByParagraph = `
<w:p>
    <w:pPr>
        <w:spacing w:before="156"/>
        <w:ind w:left="106" w:right="3" w:firstLine="0"/>
        <w:jc w:val="center"/>
        <w:rPr>
            <w:sz w:val="27"/>
            <w:szCs w:val="27"/>
        </w:rPr>
    </w:pPr>
    <w:r>
        <w:rPr>
            <w:spacing w:val="-8"/>
            <w:w w:val="80"/>
            <w:sz w:val="27"/>
            <w:szCs w:val="27"/>
        </w:rPr>
        <w:t>${escapeXml(announcementBy)}</w:t>
    </w:r>
</w:p>`;

    // 3. TITLE (centered, bold)
    const titleParagraph = `
<w:p>
    <w:pPr>
        <w:spacing w:line="249" w:lineRule="auto" w:before="107"/>
        <w:ind w:left="106" w:right="0" w:firstLine="0"/>
        <w:jc w:val="center"/>
        <w:rPr>
            <w:sz w:val="27"/>
            <w:szCs w:val="27"/>
        </w:rPr>
    </w:pPr>
    <w:r>
        <w:rPr>
            <w:spacing w:val="-6"/>
            <w:w w:val="75"/>
            <w:sz w:val="27"/>
            <w:szCs w:val="27"/>
        </w:rPr>
        <w:t>${escapeXml(title)}</w:t>
    </w:r>
</w:p>`;

    // 4. HORIZONTAL LINE - Using exact reference format
    const horizontalLine = `
<w:p>
    <w:pPr>
        <w:pStyle w:val="BodyText"/>
        <w:spacing w:before="59"/>
        <w:rPr>
            <w:sz w:val="20"/>
        </w:rPr>
    </w:pPr>
    <w:r>
        <w:rPr>
            <w:sz w:val="20"/>
        </w:rPr>
        <mc:AlternateContent>
            <mc:Choice Requires="wps">
                <w:drawing>
                    <wp:anchor distT="0" distB="0" distL="0" distR="0" allowOverlap="1" layoutInCell="1" locked="0" behindDoc="1" simplePos="0" relativeHeight="487587840">
                        <wp:simplePos x="0" y="0"/>
                        <wp:positionH relativeFrom="page">
                            <wp:posOffset>3086967</wp:posOffset>
                        </wp:positionH>
                        <wp:positionV relativeFrom="paragraph">
                            <wp:posOffset>196638</wp:posOffset>
                        </wp:positionV>
                        <wp:extent cx="1727835" cy="14604"/>
                        <wp:effectExtent l="0" t="0" r="0" b="0"/>
                        <wp:wrapTopAndBottom/>
                        <wp:docPr id="2" name="Graphic 2"/>
                        <wp:cNvGraphicFramePr>
                            <a:graphicFrameLocks/>
                        </wp:cNvGraphicFramePr>
                        <a:graphic>
                            <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                                <wps:wsp>
                                    <wps:cNvPr id="2" name="Graphic 2"/>
                                    <wps:cNvSpPr/>
                                    <wps:spPr>
                                        <a:xfrm>
                                            <a:off x="0" y="0"/>
                                            <a:ext cx="1727835" cy="14604"/>
                                        </a:xfrm>
                                        <a:custGeom>
                                            <a:avLst/>
                                            <a:gdLst/>
                                            <a:ahLst/>
                                            <a:cxnLst/>
                                            <a:rect l="l" t="t" r="r" b="b"/>
                                            <a:pathLst>
                                                <a:path w="1727835" h="14604">
                                                    <a:moveTo>
                                                        <a:pt x="1727717" y="14518"/>
                                                    </a:moveTo>
                                                    <a:lnTo>
                                                        <a:pt x="0" y="14518"/>
                                                    </a:lnTo>
                                                    <a:lnTo>
                                                        <a:pt x="0" y="0"/>
                                                    </a:lnTo>
                                                    <a:lnTo>
                                                        <a:pt x="1727717" y="0"/>
                                                    </a:lnTo>
                                                    <a:lnTo>
                                                        <a:pt x="1727717" y="14518"/>
                                                    </a:lnTo>
                                                    <a:close/>
                                                </a:path>
                                            </a:pathLst>
                                        </a:custGeom>
                                        <a:solidFill>
                                            <a:srgbClr val="000000"/>
                                        </a:solidFill>
                                    </wps:spPr>
                                    <wps:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0">
                                        <a:prstTxWarp prst="textNoShape">
                                            <a:avLst/>
                                        </a:prstTxWarp>
                                        <a:noAutofit/>
                                    </wps:bodyPr>
                                </wps:wsp>
                            </a:graphicData>
                        </a:graphic>
                    </wp:anchor>
                </w:drawing>
            </mc:Choice>
            <mc:Fallback>
                <w:pict>
                    <v:rect style="position:absolute;margin-left:243.068314pt;margin-top:15.483381pt;width:136.040748pt;height:1.1432pt;mso-position-horizontal-relative:page;mso-position-vertical-relative:paragraph;z-index:-15728640;mso-wrap-distance-left:0;mso-wrap-distance-right:0" id="docshape1" filled="true" fillcolor="#000000" stroked="false">
                        <v:fill type="solid"/>
                        <w10:wrap type="topAndBottom"/>
                    </v:rect>
                </w:pict>
            </mc:Fallback>
        </mc:AlternateContent>
    </w:r>
</w:p>`;

    const emptyParagraph = `
<w:p>
    <w:pPr>
        <w:pStyle w:val="BodyText"/>
        <w:spacing w:before="63"/>
    </w:pPr>
</w:p>`;

    // 5. BODY PARAGRAPHS
    let bodyParagraphsXML = '';
    bodyParagraphs.forEach((para, index) => {
        const spacingBefore = index === 0 ? '' : ' w:before="196"';
        bodyParagraphsXML += `
<w:p>
    <w:pPr>
        <w:pStyle w:val="BodyText"/>
        <w:spacing w:line="295" w:lineRule="auto"${spacingBefore}/>
        <w:ind w:left="128" w:firstLine="1080"/>
    </w:pPr>
    <w:r>
        <w:rPr>
            <w:spacing w:val="-8"/>
            <w:w w:val="70"/>
        </w:rPr>
        <w:t>${escapeXml(para)}</w:t>
    </w:r>
</w:p>`;
    });

    // 6. DATE PARAGRAPH
    const dateParagraph = `
<w:p>
    <w:pPr>
        <w:pStyle w:val="BodyText"/>
        <w:spacing w:before="112"/>
    </w:pPr>
</w:p>
<w:p>
    <w:pPr>
        <w:pStyle w:val="BodyText"/>
        <w:spacing w:before="1"/>
        <w:ind w:left="2504"/>
    </w:pPr>
    <w:r>
        <w:rPr>
            <w:w w:val="70"/>
        </w:rPr>
        <w:t>${escapeXml(date)}</w:t>
    </w:r>
</w:p>`;

    // Empty paragraphs
    const emptyParagraphs = `
<w:p>
    <w:pPr>
        <w:pStyle w:val="BodyText"/>
    </w:pPr>
</w:p>
<w:p>
    <w:pPr>
        <w:pStyle w:val="BodyText"/>
    </w:pPr>
</w:p>
<w:p>
    <w:pPr>
        <w:pStyle w:val="BodyText"/>
        <w:spacing w:before="277"/>
    </w:pPr>
</w:p>`;

    // 7. SIGNATURE PARAGRAPHS
    let signatureParagraphsXML = '';
    signatureLines.forEach((line, index) => {
        const text = index === 0 ? `(${escapeXml(line)})` : escapeXml(line);
        signatureParagraphsXML += `
<w:p>
    <w:pPr>
        <w:pStyle w:val="BodyText"/>
        <w:spacing w:line="300" w:lineRule="auto"/>
        <w:ind w:left="3621" w:right="2245"/>
        <w:jc w:val="center"/>
    </w:pPr>
    <w:r>
        <w:rPr>
            <w:spacing w:val="-2"/>
            <w:w w:val="80"/>
        </w:rPr>
        <w:t>${text}</w:t>
    </w:r>
</w:p>`;
    });

    const pageSettings = `
<w:sectPr>
    <w:type w:val="continuous"/>
    <w:pgSz w:w="11920" w:h="16840"/>
    <w:pgMar w:top="1580" w:bottom="280" w:left="1559" w:right="1133"/>
</w:sectPr>`;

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
    
    console.log('✅ XML generated');
    return documentXML;
}

function createDocx(documentXML, templateDir, outputPath) {
    console.log('📦 Creating DOCX...');
    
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
    console.log('✅ DOCX created');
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

function main() {
    console.log('\n' + '='.repeat(80));
    console.log('     HTML TO DOCX CONVERTER - FINAL PRODUCTION VERSION');
    console.log('='.repeat(80) + '\n');
    
    const args = process.argv.slice(2);
    
    if (args.length < 2) {
        console.error('❌ Usage: node converter.js <input.html> <output.docx>\n');
        process.exit(1);
    }
    
    const inputHtmlPath = args[0];
    const outputDocxPath = args[1];
    const templateDir = './template';
    
    if (!fs.existsSync(inputHtmlPath)) {
        console.error(`❌ Input file not found: ${inputHtmlPath}\n`);
        process.exit(1);
    }
    
    if (!fs.existsSync(templateDir)) {
        console.error('❌ Template directory not found! Run extractTemplate.js first\n');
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
        console.log('🎉 SUCCESS!');
        console.log('='.repeat(80));
        console.log(`\n✅ ${outputDocxPath}\n`);
        
    } catch (error) {
        console.error('\n❌ ERROR:', error.message);
        console.error(error.stack);
        process.exit(1);
    }
}

main();
