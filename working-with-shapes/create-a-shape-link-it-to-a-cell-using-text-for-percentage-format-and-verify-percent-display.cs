// Title: Create a rectangle shape linked to a percentage‑formatted cell and verify the displayed text with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# link rectangle shape text to a cell formatted as percent | display cell A1 percentage value in a shape using Aspose.Cells .NET | verify shape linked text shows formatted percent after CalculateFormula in Aspose.Cells | set percentage number format for a cell and bind it to a shape in C# | save workbook with shape linked to a percent‑formatted cell using Aspose.Cells
// Tags: rectangle shape linked to cell formula Aspose.Cells | percentage number format cell Aspose.Cells | shape text displays formatted cell value .NET | calculate formulas for linked shape Aspose.Cells | save workbook with shape link Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsShapeLinkPercent
{
    // The example creates a new Workbook, writes 0.25 to cell A1, applies the built‑in 0% number format, adds a rectangle shape, sets the shape's Text property to "=A1" so it reflects the cell's formatted value, forces formula calculation, prints the raw and formatted cell values along with the shape's linked text, and saves the file as ShapeLinkPercent.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Put a numeric value (0.25) into cell A1
                Cell targetCell = cells["A1"];
                targetCell.PutValue(0.25);

                // 3. Apply percentage format to the cell (Number = 9 corresponds to "0%")
                Style percentStyle = workbook.CreateStyle();
                percentStyle.Number = 9; // 0% format
                targetCell.SetStyle(percentStyle);

                // 4. Add a rectangle shape to the worksheet
                // Parameters: upperLeftRow, upperLeftColumn, upperLeftRowOffsetPixels,
                // upperLeftColumnOffsetPixels, width, height
                Shape shape = sheet.Shapes.AddRectangle(2, 0, 0, 0, 150, 50);

                // 5. Link the shape's text to the cell using a formula
                // The shape will display the formatted value of the referenced cell
                shape.Text = "=A1";

                // 6. Force calculation of formulas (required for linked shape text)
                workbook.CalculateFormula();

                // 7. Verify that the shape displays the percentage correctly
                Console.WriteLine("Cell A1 raw value: " + targetCell.Value);
                Console.WriteLine("Cell A1 displayed (formatted): " + targetCell.StringValue);
                Console.WriteLine("Shape linked text (should show percent): " + shape.Text);

                // 8. Save the workbook to verify the result manually if needed
                string outputPath = "ShapeLinkPercent.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
