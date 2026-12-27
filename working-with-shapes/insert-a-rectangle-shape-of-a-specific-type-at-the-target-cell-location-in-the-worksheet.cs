using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Load an existing workbook if it exists; otherwise create a new one.
            // -----------------------------------------------------------------
            const string inputFile = "input.xlsx";
            Workbook workbook = File.Exists(inputFile) ? new Workbook(inputFile) : new Workbook();

            // -----------------------------------------------------------------
            // 2. Access the first worksheet.
            // -----------------------------------------------------------------
            Worksheet worksheet = workbook.Worksheets[0];

            // -----------------------------------------------------------------
            // 3. Define the target cell where the rectangle will be anchored.
            // -----------------------------------------------------------------
            const string targetCellAddress = "C5";
            Cell targetCell = worksheet.Cells[targetCellAddress];
            int targetRow = targetCell.Row;       // zero‑based row index
            int targetColumn = targetCell.Column; // zero‑based column index

            // -----------------------------------------------------------------
            // 4. Define shape dimensions and offsets (in pixels).
            // -----------------------------------------------------------------
            const int offsetTop = 0;
            const int offsetLeft = 0;
            const int shapeHeight = 80;
            const int shapeWidth = 120;

            // -----------------------------------------------------------------
            // 5. Insert the rectangle shape.
            // -----------------------------------------------------------------
            RectangleShape rectangle = worksheet.Shapes.AddRectangle(
                topRow: targetRow,
                top: offsetTop,
                leftColumn: targetColumn,
                left: offsetLeft,
                height: shapeHeight,
                width: shapeWidth);

            // -----------------------------------------------------------------
            // 6. Optional: customize appearance (fill type and line style).
            // -----------------------------------------------------------------
            // Set solid fill type; color setting is omitted to avoid API version issues.
            rectangle.Fill.FillType = FillType.Solid;

            // Configure line (border) appearance.
            rectangle.Line.Weight = 1.5f;                     // Border thickness
            rectangle.Line.DashStyle = MsoLineDashStyle.Solid; // Solid line

            rectangle.AlternativeText = $"Rectangle at {targetCellAddress}";
            rectangle.Placement = PlacementType.FreeFloating; // Ensure it moves with cells

            // -----------------------------------------------------------------
            // 7. Save the workbook.
            // -----------------------------------------------------------------
            const string outputFile = "output.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Rectangle shape successfully added at cell {targetCellAddress}.");
            Console.WriteLine($"Workbook saved to \"{Path.GetFullPath(outputFile)}\".");
        }
        catch (Exception ex)
        {
            // Log any unexpected errors.
            Console.Error.WriteLine("An error occurred while inserting the rectangle shape:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}