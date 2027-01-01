// Title: Link a TextBox shape to a DATEVALUE formula cell and display the formatted date using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# link textbox shape to cell with DATEVALUE formula | display formatted date from a linked cell in a shape using Aspose.Cells .NET | set linked cell for a shape and refresh its value after CalculateFormula in Aspose.Cells | add TextBox shape linked to a date cell with built‑in number format in C# | Aspose.Cells example showing mm/dd/yyyy format in a linked shape
// Tags: textbox shape linked cell Aspose.Cells C# | DATEVALUE cell date format Aspose.Cells | refresh linked shape value after CalculateFormula | add text box shape with linked cell .NET | apply built‑in date number format workbook

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkedToDateValue
{
    // The example creates a new workbook, inserts a DATEVALUE formula into cell A1, applies a built‑in date number format, calculates formulas, adds a TextBox shape, links the shape to the cell, refreshes the shape to show the formatted date, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the output workbook will be saved
            const string outputPath = "ShapeLinkedDateValue.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // 2. Put a DATEVALUE formula into cell A1 (converts text date to serial date)
                cells["A1"].Formula = "=DATEVALUE(\"2023-08-15\")";

                // 3. Apply a built‑in date format to the cell (e.g., mm/dd/yyyy)
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Number = 14; // Built‑in format ID for "m/d/yy"
                cells["A1"].SetStyle(dateStyle);

                // 4. Calculate formulas so the DATEVALUE result is materialized
                workbook.CalculateFormula();

                // 5. Add a TextBox shape linked to the cell
                // Parameters: upper left row, top offset (pixels), upper left column, left offset (pixels), height (pixels), width (pixels)
                int upperLeftRow = 2;      // Row index (0‑based)
                int topOffset = 0;
                int upperLeftColumn = 2;   // Column index (0‑based)
                int leftOffset = 0;
                int height = 30;           // Height in pixels
                int width = 150;           // Width in pixels

                Shape textBoxShape = worksheet.Shapes.AddTextBox(
                    upperLeftRow, topOffset,
                    upperLeftColumn, leftOffset,
                    height, width);

                // 6. Link the TextBox to cell A1 (both row and column are relative)
                textBoxShape.SetLinkedCell("A1", false, false);

                // 7. Refresh the shape to display the linked cell value
                textBoxShape.UpdateSelectedValue();

                // 8. Optional visual formatting for the TextBox
                textBoxShape.Font.Size = 12;
                textBoxShape.Font.Color = System.Drawing.Color.Blue;
                // Fill and line color settings are omitted because the API version used does not expose these members.
                textBoxShape.HasLine = true;

                // 9. Save the workbook (ensure the directory exists)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The TextBox shape is linked to cell A1 and displays the formatted date.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
