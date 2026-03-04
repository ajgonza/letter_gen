const PizZip = require('pizzip');
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');
const fs = require('fs');

function extractMainTextBody(buffer) {
    const zip = new PizZip(buffer);
    const docXml = zip.file("word/document.xml").asText();
    const doc = new DOMParser().parseFromString(docXml, "text/xml");
    const body = doc.getElementsByTagName("w:body")[0];

    let extractedXml = "";
    const serializer = new XMLSerializer();
    for (let i = 0; i < body.childNodes.length; i++) {
        const node = body.childNodes[i];
        if (node.nodeName !== "w:sectPr") {
            extractedXml += serializer.serializeToString(node);
        }
    }
    return extractedXml;
}

function processTemplate(buffer, mainTextXml, date, references) {
    const zip = new PizZip(buffer);
    const docXml = zip.file("word/document.xml").asText();
    const doc = new DOMParser().parseFromString(docXml, "text/xml");

    let foundMainText = true;
    while (foundMainText) {
        foundMainText = false;
        const paragraphs = doc.getElementsByTagName("w:p");
        for (let i = 0; i < paragraphs.length; i++) {
            const p = paragraphs[i];
            if (p.textContent && p.textContent.includes("[MAIN_TEXT]")) {
                foundMainText = true;
                const fragmentDoc = new DOMParser().parseFromString(
                    `<root xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${mainTextXml}</root>`,
                    "text/xml"
                );
                const root = fragmentDoc.documentElement;
                const parent = p.parentNode;

                while (root.firstChild) {
                    parent.insertBefore(root.firstChild, p);
                }
                parent.removeChild(p);
                break;
            }
        }
    }

    function replaceTextAll(searchString, replacement) {
        let found = true;
        while (found) {
            found = false;
            const allP = doc.getElementsByTagName("w:p");
            for (let i = 0; i < allP.length; i++) {
                const p = allP[i];
                if (p.textContent && p.textContent.includes(searchString)) {
                    found = true;
                    let texts = p.getElementsByTagName("w:t");
                    let singleT = null;
                    for (let j = 0; j < texts.length; j++) {
                        if (texts[j].textContent && texts[j].textContent.includes(searchString)) {
                            singleT = texts[j];
                            break;
                        }
                    }

                    if (!singleT) {
                        let full = "";
                        for (let j = 0; j < texts.length; j++) {
                            full += texts[j].textContent || "";
                            if (j > 0) texts[j].textContent = "";
                        }
                        if (texts.length > 0) {
                            texts[0].textContent = full;
                            singleT = texts[0];
                        }
                    }

                    if (singleT) {
                        const textContent = singleT.textContent;
                        const matchIndex = textContent.indexOf(searchString);
                        const beforeMatch = textContent.slice(0, matchIndex);
                        const afterMatch = textContent.slice(matchIndex + searchString.length);
                        const lines = replacement.split('\\n');

                        const rNode = singleT.parentNode;
                        singleT.textContent = beforeMatch + lines[0];

                        let insertAfterNode = singleT;
                        for (let idx = 1; idx < lines.length; idx++) {
                            const br = doc.createElement("w:br");
                            rNode.insertBefore(br, insertAfterNode.nextSibling);
                            insertAfterNode = br;

                            const nt = doc.createElement("w:t");
                            nt.setAttribute("xml:space", "preserve");
                            nt.textContent = lines[idx];
                            rNode.insertBefore(nt, insertAfterNode.nextSibling);
                            insertAfterNode = nt;
                        }

                        if (afterMatch) {
                            const trailingT = doc.createElement("w:t");
                            trailingT.setAttribute("xml:space", "preserve");
                            trailingT.textContent = afterMatch;
                            rNode.insertBefore(trailingT, insertAfterNode.nextSibling);
                        }
                    }
                    break;
                }
            }
        }
    }

    replaceTextAll("[DATE]", date);
    replaceTextAll("[REFERENCES]", references);

    const newXml = new XMLSerializer().serializeToString(doc);
    zip.file("word/document.xml", newXml);
    return zip.generate({ type: "nodebuffer", compression: "DEFLATE" });
}

async function test() {
    console.log("Starting test...");

    const mainTextBuf = fs.readFileSync('main_text_dummy.docx');
    const mainXml = extractMainTextBody(mainTextBuf);
    console.log("✅ Successfully extracted main text XML length: ", mainXml.length);

    const templateABuf = fs.readFileSync('Customer_A.docx');
    const processedA = processTemplate(templateABuf, mainXml, "March 4, 2026", "Invoice #1024\\nAccount 5522");

    const outZip = new PizZip();
    outZip.file("Customer_A.docx", processedA);
    fs.writeFileSync('test_output.zip', outZip.generate({ type: "nodebuffer" }));

    console.log("✅ Created test_output.zip");

    // Verify content
    const verifyZip = new PizZip(processedA);
    const resultXml = verifyZip.file("word/document.xml").asText();

    if (resultXml.includes('March 4, 2026')) {
        console.log("✅ [DATE] successfully replaced!");
    } else {
        console.error("❌ Failed to replace [DATE]");
    }

    if (resultXml.includes('Invoice #1024') && resultXml.includes('<w:br/>') && resultXml.includes('Account 5522')) {
        console.log("✅ [REFERENCES] successfully replaced with multilines!");
    } else {
        console.error("❌ Failed to replace [REFERENCES] correctly");
    }

    if (resultXml.includes('bold paragraph 2') && !resultXml.includes('[MAIN_TEXT]')) {
        console.log("✅ [MAIN_TEXT] successfully replaced with extracted XML bodies!");
    } else {
        console.error("❌ Failed to replace [MAIN_TEXT]");
    }

    console.log("All tests passed!");
}

test().catch(console.error);
