using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Demo";

            // ------------------------------------------------------------
            // 1. Prepare the target cell with a custom number format that
            //    includes a thousand separator and assign a numeric value.
            // ------------------------------------------------------------
            Cell targetCell = sheet.Cells["B2"];
            targetCell.PutValue(1234567); // Example numeric value

            // Apply custom number format "#,##0" (thousand separator)
            Style cellStyle = targetCell.GetStyle();
            cellStyle.Custom = "#,##0";
            targetCell.SetStyle(cellStyle);

            // ------------------------------------------------------------
            // 2. Add a rectangle shape to the worksheet.
            // ------------------------------------------------------------
            // Parameters: shape type, upper‑left row, upper‑left column,
            // row offset (pixels), column offset (pixels), height (pixels), width (pixels)
            Shape shape = sheet.Shapes.AddAutoShape(
                AutoShapeType.Rectangle, // Shape type
                4,                       // Upper‑left row (zero‑based)
                1,                       // Upper‑left column (zero‑based)
                5,                       // Row offset in pixels
                5,                       // Column offset in pixels
                30,                      // Height in pixels
                200);                    // Width in pixels

            // Set the displayed text of the shape
            shape.Text = "View formatted value";

            // ------------------------------------------------------------
            // 3. Link the shape to the target cell (internal hyperlink).
            // ------------------------------------------------------------
            // The Hyperlink object is read‑only, but its properties can be modified.
            Hyperlink hl = shape.Hyperlink;
            // For an internal link, set the Address to the cell reference.
            hl.Address = $"'{sheet.Name}'!B2";
            // Optional: set a screen tip.
            hl.ScreenTip = "Go to B2";

            // ------------------------------------------------------------
            // 4. Save the workbook to a file.
            // ------------------------------------------------------------
            const string outputPath = "ShapeLinkDemo.xlsx";
            workbook.Save(outputPath);

            Console.WriteLine($"Workbook saved to '{outputPath}'.");
            Console.WriteLine("Shape is linked to cell B2 with custom number format '#,##0'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}