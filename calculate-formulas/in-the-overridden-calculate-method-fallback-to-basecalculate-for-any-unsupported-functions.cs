using System;
using Aspose.Cells;

namespace AsposeCellsCustomEngineDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate some data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Simple data
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["A3"].PutValue(30);

                // Formula using a standard Excel function (SUM)
                cells["B2"].Formula = "=SUM(A1:A3)";

                // -----------------------------------------------------------------
                // 2. Perform formula calculation.
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 3. Output results to the console.
                // -----------------------------------------------------------------
                Console.WriteLine("Result of SUM(A1:A3): " + cells["B2"].Value);

                // -----------------------------------------------------------------
                // 4. Demonstrate setting a built‑in document property (Company).
                // -----------------------------------------------------------------
                workbook.BuiltInDocumentProperties.Company = "MyCompany Inc.";
                Console.WriteLine("Document Company property set to: " + workbook.BuiltInDocumentProperties.Company);

                // -----------------------------------------------------------------
                // 5. Save the workbook to verify everything works.
                // -----------------------------------------------------------------
                string outputPath = "CustomEngineDemo.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Error saving workbook: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}