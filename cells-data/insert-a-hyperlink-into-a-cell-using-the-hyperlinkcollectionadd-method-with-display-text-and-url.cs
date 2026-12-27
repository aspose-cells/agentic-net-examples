// Create a new workbook
Aspose.Cells.Workbook workbook = new Aspose.Cells.Workbook();

// Access the first worksheet
Aspose.Cells.Worksheet sheet = workbook.Worksheets[0];

// Define the target cell (e.g., B2)
int row = 1;      // zero‑based index (row 2)
int column = 1;   // zero‑based index (column B)

// Set the display text for the hyperlink
sheet.Cells[row, column].PutValue("Visit Aspose");

// Add the hyperlink to the cell with the URL
// The overload adds a hyperlink to the specified range (single cell here)
sheet.Hyperlinks.Add(row, column, 1, 1, "https://www.aspose.com");

// Save the workbook to a file
workbook.Save("HyperlinkExample.xlsx");