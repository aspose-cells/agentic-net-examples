// Load an existing workbook (or create a new one if needed)
var workbook = new Aspose.Cells.Workbook("input.xlsx");

// Access the first worksheet (adjust index if a different sheet is required)
var worksheet = workbook.Worksheets[0];

// Set the bottom margin to 2 points to avoid text clipping at the bottom
worksheet.PageSetup.BottomMargin = 2; // BottomMargin is measured in points

// Save the modified workbook
workbook.Save("output.xlsx");