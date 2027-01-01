using System;
using System.IO;
using Aspose.Cells;

namespace SplitPanesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some sample data to visualize the split effect
                worksheet.Cells["A1"].PutValue("Header");
                for (int i = 1; i <= 30; i++)
                {
                    worksheet.Cells[$"A{i + 1}"].PutValue($"Row {i}");
                    worksheet.Cells[$"B{i + 1}"].PutValue(i * 10);
                }

                // Split the worksheet at row 10 (zero‑based index 9) and column 5 (zero‑based index 4)
                // Aspose.Cells provides FreezePanes to create separate scrolling regions.
                // The parameters are: row index, column index, number of frozen rows, number of frozen columns.
                worksheet.FreezePanes(9, 4, 9, 4);

                // Optional: verify the pane state (for debugging)
                Console.WriteLine("PaneState after split: " + worksheet.PaneState);

                // Save the workbook
                string outputPath = "SplitPanesDemo.xlsx";

                // Ensure the directory exists before saving
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}