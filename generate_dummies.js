const PizZip = require('pizzip');
const fs = require('fs');

// 1. Create Main Text
const mainZip = new PizZip();
mainZip.file('word/document.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>This is the extracted main text paragraph 1.</w:t></w:r></w:p><w:p><w:r><w:b/><w:t>This is a bold paragraph 2.</w:t></w:r></w:p><w:sectPr/></w:body></w:document>');
fs.writeFileSync('main_text_dummy.docx', mainZip.generate({ type: 'nodebuffer' }));
console.log('Created main_text_dummy.docx');

// 2. Create Template 1
const template1Zip = new PizZip();
template1Zip.file('word/document.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Letter Template 1</w:t></w:r></w:p><w:p><w:r><w:t>Generated on: [DATE]</w:t></w:r></w:p><w:p><w:r><w:t xml:space="preserve">Dear Customer, </w:t></w:r></w:p><w:p><w:r><w:t>[MAIN_TEXT]</w:t></w:r></w:p><w:p><w:r><w:t>References:</w:t></w:r></w:p><w:p><w:r><w:t>[REFERENCES]</w:t></w:r></w:p><w:sectPr/></w:body></w:document>');
fs.writeFileSync('Customer_A.docx', template1Zip.generate({ type: 'nodebuffer' }));
console.log('Created Customer_A.docx');

// 3. Create Template 2
const template2Zip = new PizZip();
template2Zip.file('word/document.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Letter Template 2</w:t></w:r></w:p><w:p><w:r><w:t>Date: </w:t><w:t>[DATE]</w:t></w:r></w:p><w:p><w:r><w:t>[MAIN_TEXT]</w:t></w:r></w:p><w:p><w:r><w:t>Ref details: [REFERENCES]</w:t></w:r></w:p><w:sectPr/></w:body></w:document>');
fs.writeFileSync('Customer_B.docx', template2Zip.generate({ type: 'nodebuffer' }));
console.log('Created Customer_B.docx');
