using System;
using System.IO;
using Aspose.Cells;

namespace CustomFunctionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate some sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample numeric values.
                cells["A1"].PutValue(10);
                cells["B1"].PutValue(20);
                cells["A2"].PutValue(30);
                cells["B2"].PutValue(40);

                // Use the built‑in SUM function to add the four numbers.
                // The formula can reference individual cells or a range.
                cells["C1"].Formula = "=SUM(A1,B1,A2,B2)";

                // -----------------------------------------------------------------
                // 2. Force calculation of formulas.
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 3. Output the result.
                // -----------------------------------------------------------------
                Console.WriteLine("Result of SUM(A1,B1,A2,B2): " + cells["C1"].StringValue);

                // -----------------------------------------------------------------
                // 4. Save the workbook to verify the result in Excel (optional).
                // -----------------------------------------------------------------
                string outPath = "CustomFunctionResult.xlsx";

                // Ensure the directory exists before saving.
                string outDir = Path.GetDirectoryName(Path.GetFullPath(outPath));
                if (!Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }

                workbook.Save(outPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outPath}");
            }
            catch (Exception ex)
            {
                // Log any unexpected errors.
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}