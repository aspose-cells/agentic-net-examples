using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace AsposeCellsNonExponentialDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Prepare output directory
                string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "Output");
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate cells with numeric values that would normally be shown in scientific notation
                cells["A1"].PutValue(123456789012345L);      // Large integer
                cells["A2"].PutValue(0.000000123456789);    // Small decimal
                cells["A3"].PutValue(1.23e+30);             // Explicit exponential notation
                cells["A4"].PutValue(-9.87e-25);            // Negative small number

                // Apply a custom number format to display numbers without exponent
                Style style = workbook.CreateStyle();
                style.Custom = "0.##############################"; // Up to 30 decimal places without exponent
                StyleFlag flag = new StyleFlag { NumberFormat = true };
                cells["A1"].SetStyle(style, flag);
                cells["A2"].SetStyle(style, flag);
                cells["A3"].SetStyle(style, flag);
                cells["A4"].SetStyle(style, flag);

                // Configure TxtSaveOptions to use the displayed style (non‑exponential)
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    Separator = ',',
                    Encoding = System.Text.Encoding.UTF8,
                    // Use the displayed style when exporting cell values
                    FormatStrategy = CellValueFormatStrategy.DisplayStyle
                };

                // Save the workbook as CSV using the configured options
                string csvPath = Path.Combine(outputDir, "NonExponentialNumbers.csv");
                workbook.Save(csvPath, saveOptions);

                Console.WriteLine("Workbook saved successfully to:");
                Console.WriteLine(csvPath);
                Console.WriteLine();

                // Read and display the generated CSV content
                if (File.Exists(csvPath))
                {
                    Console.WriteLine("Content of the generated CSV (should show numbers without exponent):");
                    Console.WriteLine(File.ReadAllText(csvPath));
                }
                else
                {
                    Console.WriteLine("CSV file was not found after saving.");
                }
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