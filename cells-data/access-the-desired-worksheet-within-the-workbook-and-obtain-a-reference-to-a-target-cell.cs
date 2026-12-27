// Load an existing workbook (replace with your file path)
Aspose.Cells.Workbook workbook = new Aspose.Cells.Workbook("input.xlsx");

// Access the desired worksheet by name (or use index: workbook.Worksheets[0])
Aspose.Cells.Worksheet worksheet = workbook.Worksheets["Sheet1"];

// Obtain a reference to the target cell (e.g., cell B2)
Aspose.Cells.Cell targetCell = worksheet.Cells["B2"];

// Example: read the value of the target cell
object cellValue = targetCell.Value;