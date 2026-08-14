// Function to handle conversion using client-side JS libraries
async function convertPdfToDocx(pdfBlob) {
    // 1. Read PDF binary data using PDF.js
    const pdfData = await pdfBlob.arrayBuffer();
    const pdf = await pdfjsLib.getDocument({ data: pdfData }).promise;
    
    let textContent = "";
    
    // 2. Extract text page by page
    for (let i = 1; i <= pdf.numPages; i++) {
        const page = await pdf.getPage(i);
        const text = await page.getTextContent();
        const pageText = text.items.map(item => item.str).join(" ");
        textContent += pageText + "\n\n";
    }

    // 3. Create a Microsoft Word document (.docx)
    const doc = new docx.Document({
        sections: [{
            properties: {},
            children: [
                new docx.Paragraph({
                    children: [new docx.TextRun(textContent)]
                })
            ]
        }]
    });

    // 4. Generate and trigger DOCX file download
    const docxBlob = await docx.Packer.toBlob(doc);
    const link = document.createElement("a");
    link.href = URL.createObjectURL(docxBlob);
    link.download = "converted_document.docx";
    link.click();
}
