// Load an existing workbook
Aspose.Cells.Workbook workbook = new Aspose.Cells.Workbook("input.xlsx");

// Get the currently selected (active) worksheet
Aspose.Cells.Worksheet worksheet = workbook.Worksheets[workbook.Worksheets.ActiveSheetIndex];

// Retrieve the collection of shapes on the worksheet
Aspose.Cells.Drawing.ShapeCollection shapes = worksheet.Shapes;

// Example: iterate through the shapes for further processing
foreach (Aspose.Cells.Drawing.Shape shape in shapes)
{
    // Perform any required operations with each shape
    // For instance, output the shape name and type
    System.Console.WriteLine($"Shape Name: {shape.Name}, Type: {shape.Type}");
}

// (Optional) Save the workbook if any modifications were made
// workbook.Save("output.xlsx");