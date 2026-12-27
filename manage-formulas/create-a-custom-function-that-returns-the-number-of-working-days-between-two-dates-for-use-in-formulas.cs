using System;
using System.IO;
using Aspose.Cells;

namespace WorkingDaysCustomFunctionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Input sample dates.
                // A1 = 2023‑04‑03 (Monday)
                // B1 = 2023‑04‑14 (Friday)
                cells["A1"].PutValue(new DateTime(2023, 4, 3));
                cells["B1"].PutValue(new DateTime(2023, 4, 14));

                // Apply date format for readability.
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Custom = "mm/dd/yyyy";
                cells["A1"].SetStyle(dateStyle);
                cells["B1"].SetStyle(dateStyle);

                // Use the built‑in NETWORKDAYS function to calculate working days (Monday‑Friday).
                cells["C1"].Formula = "=NETWORKDAYS(A1,B1)";

                // Calculate all formulas.
                workbook.CalculateFormula();

                // Retrieve and display the result.
                object result = cells["C1"].Value;
                Console.WriteLine($"Working days between {cells["A1"].DisplayStringValue} and {cells["B1"].DisplayStringValue}: {result}");

                // Optionally, save the workbook to verify the formula works in Excel.
                string outputPath = "WorkingDaysDemo.xlsx";

                // Ensure the directory exists before saving.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}