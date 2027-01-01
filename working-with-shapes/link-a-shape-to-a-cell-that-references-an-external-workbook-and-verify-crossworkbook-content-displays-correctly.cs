// Title: Link a rectangle shape to an external workbook cell and verify cross‑workbook values using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# link shape hyperlink to a cell in another workbook | Create external workbook link and shape reference in an Excel file with Aspose.Cells | Validate formula results from an external workbook after adding a shape hyperlink in C# | Set free‑floating shape placement and hyperlink to an external sheet using Aspose.Cells | Read cross‑workbook cell values programmatically after linking a shape in .NET
// Tags: shape hyperlink external workbook Aspose.Cells | add external link to workbook C# | cross‑workbook formula evaluation Aspose.Cells | freefloating shape placement Aspose.Cells | verify external cell values programmatically

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace LinkShapeToExternalCellDemo
{
    // The example creates an external workbook with sample data, saves it, then builds a destination workbook, adds an external link to the first workbook, inserts formulas that reference the external cells, adds a rectangle shape whose hyperlink points to the same external cell, sets the shape to free‑floating placement, calculates formulas to resolve values, prints the retrieved cell values and shape hyperlink for verification, and finally saves the destination workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the workbooks
            string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "output");
            Directory.CreateDirectory(outputDir);

            string externalWorkbookPath = Path.Combine(outputDir, "ExternalData.xlsx");
            string destinationWorkbookPath = Path.Combine(outputDir, "Destination.xlsx");

            try
            {
                // -------------------------------------------------
                // 1. Create the external workbook with sample data
                // -------------------------------------------------
                Workbook externalWb = new Workbook();
                Worksheet extSheet = externalWb.Worksheets[0];
                extSheet.Name = "DataSheet";

                // Put values that will be referenced later
                extSheet.Cells["A1"].PutValue("Cross‑Workbook Value");
                extSheet.Cells["B1"].PutValue(12345);

                // Save the external workbook to disk
                externalWb.Save(externalWorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"External workbook saved to: {externalWorkbookPath}");

                // -------------------------------------------------
                // 2. Create the destination workbook
                // -------------------------------------------------
                Workbook destWb = new Workbook();
                Worksheet destSheet = destWb.Worksheets[0];
                destSheet.Name = "Main";

                // -------------------------------------------------
                // 3. Add an external link to the destination workbook
                // -------------------------------------------------
                destWb.Worksheets.ExternalLinks.Add(
                    externalWorkbookPath,
                    new string[] { "DataSheet!A1", "DataSheet!B1" });

                // -------------------------------------------------
                // 4. Insert formulas that reference the external workbook
                // -------------------------------------------------
                string externalFileName = Path.GetFileName(externalWorkbookPath);
                destSheet.Cells["C3"].Formula = $"='[{externalFileName}]DataSheet'!A1";
                destSheet.Cells["C4"].Formula = $"='[{externalFileName}]DataSheet'!B1";

                // -------------------------------------------------
                // 5. Add a shape and link it to the same external cell (A1)
                // -------------------------------------------------
                Shape shape = destSheet.Shapes.AddAutoShape(
                    AutoShapeType.Rectangle, // shape type
                    5,                       // upper left row
                    5,                       // upper left column
                    0,                       // top offset (pixels)
                    0,                       // left offset (pixels)
                    120,                     // height (pixels)
                    250);                    // width (pixels)

                shape.Name = "LinkedShape";
                shape.Placement = PlacementType.FreeFloating; // keep shape independent of cell movement

                // Set hyperlink to the external cell (same syntax as formula)
                shape.Hyperlink.Address = $"[{externalFileName}]DataSheet!A1";
                shape.Hyperlink.ScreenTip = "Click to view external value";

                // Optional: give the shape some visual text
                shape.Text = "Click to view external value";

                // -------------------------------------------------
                // 6. Calculate formulas so that referenced values are resolved
                // -------------------------------------------------
                destWb.CalculateFormula();

                // -------------------------------------------------
                // 7. Verify that the cross‑workbook values are correctly loaded
                // -------------------------------------------------
                string valueC3 = destSheet.Cells["C3"].StringValue;
                string valueC4 = destSheet.Cells["C4"].StringValue;

                Console.WriteLine($"Cell C3 (external A1) value: {valueC3}");
                Console.WriteLine($"Cell C4 (external B1) value: {valueC4}");

                // Verify shape hyperlink
                Console.WriteLine($"Shape '{shape.Name}' hyperlink address: {shape.Hyperlink.Address}");

                // -------------------------------------------------
                // 8. Save the destination workbook
                // -------------------------------------------------
                destWb.Save(destinationWorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Destination workbook saved to: {destinationWorkbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
