using System;
using Aspose.Cells;

namespace FreezePanesAfterAutoFit
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "FreezePanesAfterAutoFit.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Populate the worksheet with sample data
                // Header row
                worksheet.Cells["A1"].PutValue("Product");
                worksheet.Cells["B1"].PutValue("Description");
                worksheet.Cells["C1"].PutValue("Quantity");
                worksheet.Cells["D1"].PutValue("Unit Price");
                worksheet.Cells["E1"].PutValue("Total");

                // Sample rows
                worksheet.Cells["A2"].PutValue("Apple");
                worksheet.Cells["B2"].PutValue("Fresh red apples from the orchard");
                worksheet.Cells["C2"].PutValue(120);
                worksheet.Cells["D2"].PutValue(0.75);
                worksheet.Cells["E2"].Formula = "=C2*D2";

                worksheet.Cells["A3"].PutValue("Banana");
                worksheet.Cells["B3"].PutValue("Ripe bananas, sweet and soft");
                worksheet.Cells["C3"].PutValue(85);
                worksheet.Cells["D3"].PutValue(0.55);
                worksheet.Cells["E3"].Formula = "=C3*D3";

                worksheet.Cells["A4"].PutValue("Cherry");
                worksheet.Cells["B4"].PutValue("Dark red cherries, packed in a box");
                worksheet.Cells["C4"].PutValue(200);
                worksheet.Cells["D4"].PutValue(1.20);
                worksheet.Cells["E4"].Formula = "=C4*D4";

                // 3. Auto‑fit all columns so that the content is fully visible
                worksheet.AutoFitColumns();

                // Optional: display the calculated column widths in the console
                Console.WriteLine("Column widths after AutoFit:");
                for (int col = 0; col < 5; col++)
                {
                    double width = worksheet.Cells.GetColumnWidth(col);
                    Console.WriteLine($"  Column {(char)('A' + col)}: {width:F2}");
                }

                // 4. Freeze panes at cell C3 (row index 2, column index 2)
                // This will keep rows 1‑2 and columns A‑B visible while scrolling.
                // The parameters are: row index, column index, frozen rows, frozen columns.
                // Row and column indices are zero‑based.
                worksheet.FreezePanes(2, 2, 2, 2);

                // 5. Re‑calculate formulas after any changes (good practice)
                workbook.CalculateFormula();

                // 6. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any exception will be reported; no failures are hidden.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}