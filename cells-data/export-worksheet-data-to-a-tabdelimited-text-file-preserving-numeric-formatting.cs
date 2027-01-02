using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorksheetToTabDelimited
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file (if you have one). If not, we will create a workbook programmatically.
            string sourceExcelPath = "SampleData.xlsx";
            // Path to the output tab‑delimited text file.
            string outputTxtPath = "ExportedData.txt";

            try
            {
                Workbook workbook;

                // ------------------------------------------------------------
                // 1. Load an existing workbook if it exists, otherwise create one.
                // ------------------------------------------------------------
                if (File.Exists(sourceExcelPath))
                {
                    workbook = new Workbook(sourceExcelPath);
                    Console.WriteLine($"Loaded workbook from \"{sourceExcelPath}\".");
                }
                else
                {
                    // Create a new workbook with sample data and numeric formatting.
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Header
                    cells["A1"].PutValue("Product");
                    cells["B1"].PutValue("Quantity");
                    cells["C1"].PutValue("Unit Price");
                    cells["D1"].PutValue("Total");

                    // Sample rows
                    cells["A2"].PutValue("Apple");
                    cells["B2"].PutValue(150);
                    cells["C2"].PutValue(0.75);
                    cells["D2"].Formula = "=B2*C2";

                    cells["A3"].PutValue("Orange");
                    cells["B3"].PutValue(200);
                    cells["C3"].PutValue(0.60);
                    cells["D3"].Formula = "=B3*C3";

                    // Apply numeric formatting (two decimal places) to the price and total columns.
                    Style priceStyle = workbook.CreateStyle();
                    priceStyle.Number = 2; // Built‑in format: "0.00"
                    StyleFlag flag = new StyleFlag { NumberFormat = true };

                    cells["C2"].SetStyle(priceStyle, flag);
                    cells["C3"].SetStyle(priceStyle, flag);
                    cells["D2"].SetStyle(priceStyle, flag);
                    cells["D3"].SetStyle(priceStyle, flag);

                    // Calculate formulas so that totals are populated.
                    workbook.CalculateFormula();

                    // Save the sample workbook (optional, just for reference).
                    workbook.Save(sourceExcelPath);
                    Console.WriteLine($"Created sample workbook \"{sourceExcelPath}\".");
                }

                // ------------------------------------------------------------
                // 2. Prepare save options for tab‑delimited export.
                // ------------------------------------------------------------
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.TabDelimited)
                {
                    // Use a tab character as the column separator.
                    Separator = '\t'
                };

                // ------------------------------------------------------------
                // 3. Export the first worksheet to a tab‑delimited text file.
                // ------------------------------------------------------------
                // Set the active sheet to the one we want to export.
                workbook.Worksheets.ActiveSheetIndex = 0;

                try
                {
                    workbook.Save(outputTxtPath, saveOptions);
                    Console.WriteLine($"Worksheet exported successfully to \"{outputTxtPath}\" as tab‑delimited text.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Error while saving the tab‑delimited file:");
                    Console.WriteLine(saveEx.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}