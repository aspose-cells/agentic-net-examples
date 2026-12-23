// Create a new workbook
var workbook = new Aspose.Cells.Workbook();

// Get the first worksheet
var sheet = workbook.Worksheets[0];

// Put a sample text into cell A1
sheet.Cells["A1"].PutValue("Aspose.CellsDemo");

// Add a textbox shape (row, column, top, left, width, height)
// Here we place it at row 2, column 2 with size 200x50 points
var shape = sheet.Shapes.AddTextBox(2, 2, 0, 0, 200, 50);

// Link the shape's text to cell A1 using LEFT and RIGHT functions.
// This example extracts the first 7 characters and the last 4 characters.
shape.Text = "=LEFT(A1,7) & RIGHT(A1,4)";

// Optionally, format the shape (font size, alignment, etc.)
shape.Font.Size = 12;
shape.Font.IsBold = true;
shape.TextHorizontalAlignment = Aspose.Cells.TextAlignmentType.Center;

// Save the workbook
workbook.Save("LinkedShape.xlsx");