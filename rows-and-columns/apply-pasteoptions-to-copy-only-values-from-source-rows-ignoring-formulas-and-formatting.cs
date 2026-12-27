using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace PasteValuesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Output file path (can be overridden via command‑line arguments)
            string outputPath = "PasteValuesDemo_Output.xlsx";

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a source workbook with sample data, formulas and formatting
                // -----------------------------------------------------------------
                Workbook sourceWorkbook = new Workbook();
                Worksheet srcSheet = sourceWorkbook.Worksheets[0];
                Cells srcCells = srcSheet.Cells;

                // Header row with formatting
                srcCells["A1"].PutValue("Item");
                srcCells["B1"].PutValue("Quantity");
                srcCells["C1"].PutValue("Price");
                srcCells["D1"].PutValue("Total");
                Style headerStyle = sourceWorkbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundColor = Color.LightGray;
                headerStyle.Pattern = BackgroundType.Solid;
                srcCells["A1:D1"].SetStyle(headerStyle);

                // Data rows
                srcCells["A2"].PutValue("Apple");
                srcCells["B2"].PutValue(10);
                srcCells["C2"].PutValue(0.5);
                srcCells["D2"].Formula = "=B2*C2";

                srcCells["A3"].PutValue("Orange");
                srcCells["B3"].PutValue(20);
                srcCells["C3"].PutValue(0.3);
                srcCells["D3"].Formula = "=B3*C3";

                // Calculate formulas so that values are materialised
                sourceWorkbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 2. Create a destination worksheet where we will paste only values
                // -----------------------------------------------------------------
                Worksheet destSheet = sourceWorkbook.Worksheets.Add("ValuesOnly");

                // -----------------------------------------------------------------
                // 3. Configure PasteOptions to copy only values (no formulas, no formatting)
                // -----------------------------------------------------------------
                PasteOptions pasteOptions = new PasteOptions
                {
                    // PasteType.Values copies only the raw values of the source cells.
                    PasteType = PasteType.Values
                };

                // -----------------------------------------------------------------
                // 4. Perform the copy operation
                //    Copy rows 1‑3 (zero‑based indices 0‑2) from source to destination.
                // -----------------------------------------------------------------
                // Define the source range (rows 0‑2, columns A‑D)
                AsposeRange srcRange = srcSheet.Cells.CreateRange(0, 0, 3, 4);
                // Define the destination range starting at A1
                AsposeRange destRange = destSheet.Cells.CreateRange(0, 0, 3, 4);
                // Copy using the PasteOptions (values only)
                srcRange.Copy(destRange, pasteOptions);

                // -----------------------------------------------------------------
                // 5. Save the workbook
                // -----------------------------------------------------------------
                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                sourceWorkbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Rows were copied with PasteOptions set to Values only (formulas and formatting ignored).");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}