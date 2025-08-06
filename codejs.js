const fs = require("fs");
const XLSX = require("xlsx");
const { PDFDocument, rgb, degrees } = require("pdf-lib");
const fontkit = require("fontkit");
const { exec } = require("child_process");

// Load the Excel data
const excelFile = "land.xlsx"; // Replace with your Excel file path
const workbook = XLSX.readFile(excelFile);
const sheetName = workbook.SheetNames[0];
const data = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);

// Dictionary mapping of coordinates, font sizes, and max chars for each page
const FONT_SIZE = 11;

// Page 1 Fields
const FIELDS_PAGE_1 = {
  RajasvGram: { coords: [170, 505], fontSize: FONT_SIZE, maxChars: 20 },
  ThanaNo: { coords: [440, 505], fontSize: FONT_SIZE, maxChars: 15 },
  HalkaNo: { coords: [630, 505], fontSize: FONT_SIZE, maxChars: 10 },
  PoliceStation: { coords: [170, 480], fontSize: FONT_SIZE, maxChars: 20 },
  Anchal: { coords: [440, 480], fontSize: FONT_SIZE, maxChars: 15 },
  Zila: { coords: [630, 480], fontSize: FONT_SIZE, maxChars: 10 },
  RaiyatName: { coords: [50, 380], fontSize: FONT_SIZE, maxChars: 20 },
  RaiyatFathersName: { coords: [50, 340], fontSize: FONT_SIZE, maxChars: 20 },
  Pata: { coords: [175, 380], fontSize: FONT_SIZE, maxChars: 20 },
  Khata: { coords: [280, 380], fontSize: FONT_SIZE, maxChars: 10 },
  Khesra: { coords: [320, 380], fontSize: FONT_SIZE, maxChars: 10 },
  Rakba: { coords: [365, 380], fontSize: FONT_SIZE, maxChars: 10 },
  ChauhaddiNorth: { coords: [420, 380], fontSize: FONT_SIZE, maxChars: 25 },
  ChauhaddiSouth: { coords: [420, 340], fontSize: FONT_SIZE, maxChars: 25 },
  ChauhaddiEast: { coords: [420, 300], fontSize: FONT_SIZE, maxChars: 25 },
  ChauhaddiWest: { coords: [420, 260], fontSize: FONT_SIZE, maxChars: 25 },
  Type: { coords: [575, 380], fontSize: FONT_SIZE, maxChars: 10 },
  Lagaan: { coords: [615, 380], fontSize: FONT_SIZE, maxChars: 10 },
  JamabandiNo: { coords: [655, 380], fontSize: FONT_SIZE, maxChars: 10 },
  Base: { coords: [695, 380], fontSize: FONT_SIZE, maxChars: 10 },
  Abhiyukat: { coords: [755, 380], fontSize: FONT_SIZE, maxChars: 25 },
  Place: { coords: [87, 63], fontSize: FONT_SIZE, maxChars: 25 },
  Date: { coords: [330, 63], fontSize: FONT_SIZE, maxChars: 30 },
  Mobile: { coords: [110, 40], fontSize: FONT_SIZE, maxChars: 15 },
  AadharNo: { coords: [380, 40], fontSize: FONT_SIZE, maxChars: 20 },
};

// Page 2 Fields
const FIELDS_PAGE_2 = {
  P3Anchal: { coords: [140, 105], fontSize: FONT_SIZE, maxChars: 20 },
  P3Zila: { coords: [163, 105], fontSize: FONT_SIZE, maxChars: 20 },
  P1: { coords: [237, 120], fontSize: FONT_SIZE, maxChars: 50 },
  P1F: { coords: [237, 410], fontSize: FONT_SIZE, maxChars: 50 },
  P2: { coords: [267, 120], fontSize: FONT_SIZE, maxChars: 50 },
  P2F: { coords: [267, 410], fontSize: FONT_SIZE, maxChars: 50 },
  P3: { coords: [297, 120], fontSize: FONT_SIZE, maxChars: 50 },
  P3F: { coords: [297, 410], fontSize: FONT_SIZE, maxChars: 50 },
  P3Gram: { coords: [380, 110], fontSize: FONT_SIZE, maxChars: 20 },
  P3Tola: { coords: [380, 350], fontSize: FONT_SIZE, maxChars: 20 },
  P3Post: { coords: [380, 495], fontSize: FONT_SIZE, maxChars: 20 },
  P3PS: { coords: [410, 110], fontSize: FONT_SIZE, maxChars: 20 },
  P3AA: { coords: [410, 240], fontSize: FONT_SIZE, maxChars: 20 },
  P3Z: { coords: [410, 365], fontSize: FONT_SIZE, maxChars: 20 },
  P3Jaati: { coords: [410, 465], fontSize: FONT_SIZE, maxChars: 20 },
  P3Punji: { coords: [435, 420], fontSize: FONT_SIZE, maxChars: 20 },
  P3Pitta: { coords: [465, 60], fontSize: FONT_SIZE, maxChars: 20 },
  P3Gram1: { coords: [465, 250], fontSize: FONT_SIZE, maxChars: 20 },
  P3Rgram: { coords: [465, 420], fontSize: FONT_SIZE, maxChars: 20 },
  P3Anchal1: { coords: [495, 65], fontSize: FONT_SIZE, maxChars: 20 },
  P3JNO: { coords: [495, 275], fontSize: FONT_SIZE, maxChars: 20 },
  P3K: { coords: [495, 430], fontSize: FONT_SIZE, maxChars: 20 },
  P3Khata: { coords: [525, 90], fontSize: FONT_SIZE, maxChars: 20 },
  P3Khesra: { coords: [525, 270], fontSize: FONT_SIZE, maxChars: 20 },
  P3Rakba: { coords: [525, 470], fontSize: FONT_SIZE, maxChars: 20 },
  P3Lagaan: { coords: [564, 68], fontSize: FONT_SIZE, maxChars: 20 },

  // Add more fields specific to Page 2...
};
    
// Page 3 Fields
const FIELDS_PAGE_3 = {
  UTRaiyatName: { coords: [140, 40], fontSize: FONT_SIZE, maxChars: 30 },
  UTRaiyatFathersName: { coords: [190, 40], fontSize: FONT_SIZE, maxChars: 30 },
  UTPata: { coords: [140, 155], fontSize: FONT_SIZE, maxChars: 20 },
  UTKhata: { coords: [140, 252], fontSize: FONT_SIZE, maxChars: 10 },
  UTKhesra: { coords: [140, 290], fontSize: FONT_SIZE, maxChars: 10 },
  UTRakba: { coords: [140, 340], fontSize: FONT_SIZE, maxChars: 10 },
  UTChauhaddiNorth: { coords: [140, 390], fontSize: FONT_SIZE, maxChars: 25 },
  UTChauhaddiSouth: { coords: [180, 390], fontSize: FONT_SIZE, maxChars: 25 },
  UTChauhaddiEast: { coords: [220, 390], fontSize: FONT_SIZE, maxChars: 25 },
  UTChauhaddiWest: { coords: [260, 390], fontSize: FONT_SIZE, maxChars: 25 },
  UTJamabandiNo: { coords: [140, 530], fontSize: FONT_SIZE, maxChars: 10 },

  // Add more fields specific to Page 3...
};

// Function to split text into lines based on max characters
function splitTextToFit(text, maxChars) {
  const words = text.split(" ");
  const lines = [];
  let currentLine = "";

  for (const word of words) {
    if (currentLine.length + word.length + 1 <= maxChars) {
      currentLine += word + " "; // Add the word and a space
    } else {
      lines.push(currentLine.trim()); // Append the current line to lines
      currentLine = word + " "; // Start a new line with the current word
    }
  }

  if (currentLine) {
    lines.push(currentLine.trim());
  }

  return lines;
}

// Function to draw text on a specific page using the corresponding data dictionary
async function drawTextOnPage(page, dataDict, font, pageIndex) {
  let FIELDS; // Dictionary for fields on the current page

  // Select the appropriate field dictionary based on the page index
  if (pageIndex === 0) {
    FIELDS = FIELDS_PAGE_1; // Fields for Page 1
  } else if (pageIndex === 1) {
    FIELDS = FIELDS_PAGE_2; // Fields for Page 2 (rotation applied)
  } else if (pageIndex === 2) {
    FIELDS = FIELDS_PAGE_3; // Fields for Page 3 (rotation applied)
  } else {
    console.error("No field mapping for this page index.");
    return;
  }

  const prefixes = {
    RaiyatFathersName: "पिता: ",
    ChauhaddiNorth: "उo: ",
    ChauhaddiSouth: "दo: ",
    ChauhaddiEast: "पूo: ",
    ChauhaddiWest: "पo: ",
    UTRaiyatFathersName: "पिता: ",
    UTChauhaddiNorth: "उo: ",
    UTChauhaddiSouth: "दo: ",
    UTChauhaddiEast: "पूo: ",
    UTChauhaddiWest: "पo: ",
  };

  const postfixes = {
    Rakba: " डिo",
  };

  for (const field in FIELDS) {
    const { coords, fontSize, maxChars } = FIELDS[field];
    const [x, y] = coords;

    const originalText = String(dataDict[field] || "");
    const prefix = prefixes[field] || "";
    let text = prefix ? prefix + originalText : originalText;
    text = postfixes[field] ? text + postfixes[field] : text;

    if (!text) continue; // Skip empty fields

    const lines = splitTextToFit(text, maxChars);
    const lineHeight = fontSize * 1.1; // Reduced line height

    // If prefix exists, measure its width for offset
    let prefixWidth = 0;
    if (prefix) {
      prefixWidth = font.widthOfTextAtSize(prefix, fontSize);
    }

    for (let i = 0; i < lines.length; i++) {
      let drawX = x;
      let drawY = y;
      let rotation = degrees(0);

      // For the first line, use the full text (with prefix), for others, remove prefix
      let lineText = lines[i];
      if (i > 0 && prefix) {
        // Remove prefix from subsequent lines if present
        if (lineText.startsWith(prefix)) {
          lineText = lineText.slice(prefix.length);
        }
      }

      if (pageIndex === 1) {
        // Page 2: rotate and adjust y for each line
        rotation = degrees(90);
        drawY = y - i * lineHeight;
        if (i > 0 && prefix) {
          drawX = x + prefixWidth;
        }
      } else if (pageIndex === 2) {
        // Page 3: rotate and adjust x for each line (since text is vertical)
        rotation = degrees(90);
        drawX = x + i * lineHeight;
        if (i > 0 && prefix) {
          drawY = y + prefixWidth;
        }
      } else {
        // Page 1: normal, adjust y for each line
        drawY = y - i * lineHeight;
        if (i > 0 && prefix) {
          drawX = x + prefixWidth;
        }
      }

      page.drawText(lineText, {
        x: drawX,
        y: drawY,
        size: fontSize,
        color: rgb(0, 0, 0.55), // font color
        font,
        rotate: rotation, // Apply the rotation for vertical alignment
      });
    }
  }
}

// Function to fill all pages of the PDF with data specific to each page
async function fillPDF(templatePdfBytes, dataDict) {
  const pdfDoc = await PDFDocument.load(templatePdfBytes);
  pdfDoc.registerFontkit(fontkit);

  const pages = pdfDoc.getPages();

  // Load the font once per document
  const fontBytes = fs.readFileSync("fonts/Nirmala.ttf");
  const font = await pdfDoc.embedFont(fontBytes);

  // Fill each page with data from the corresponding dictionary
  for (let i = 0; i < pages.length; i++) {
    await drawTextOnPage(pages[i], dataDict, font, i);
  }

  return pdfDoc.save();
}

// Function to generate individual PDFs for each row of data
async function generateIndividualPdfs(excelData, templatePdfPath) {
  const templatePdfBytes = fs.readFileSync(templatePdfPath);

  for (let i = 0; i < excelData.length; i++) {
    const dataDict = excelData[i];
    const filledPdfBytes = await fillPDF(templatePdfBytes, dataDict);

    const outputPdfPath = `Filled/Filled_Prapatra_2_${i + 1}.pdf`;
    fs.writeFileSync(outputPdfPath, filledPdfBytes);
    console.log(`PDF generated for row ${i + 1} at ${outputPdfPath}`);

    openFile(outputPdfPath); // Open each generated PDF
  }
}

// Function to open the generated file
function openFile(filePath) {
  const platform = process.platform;

  if (platform === "win32") {
    exec(`start ${filePath}`);
  } else if (platform === "darwin") {
    exec(`open ${filePath}`);
  } else {
    exec(`xdg-open ${filePath}`);
  }
}

// Main execution
(async () => {
  const templatePdf = "Prapatra_all.pdf"; // PDF template with multiple pages

  // Generate individual PDFs for each row
  await generateIndividualPdfs(data, templatePdf);
})();
