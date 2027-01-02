using System;
using System.IO;
using Aspose.Cells;

namespace ClearAutoFilterDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Work with the first worksheet (adjust index if needed)
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure an AutoFilter is defined
                if (worksheet.AutoFilter == null || string.IsNullOrEmpty(worksheet.AutoFilter.Range))
                {
                    Console.WriteLine("No AutoFilter range is defined on the worksheet.");
                }
                else
                {
                    // Column AJ corresponds to index 35 (zero‑based)
                    const int columnAjIndex = 35;

                    try
                    {
                        // Remove filter criteria for column AJ
                        worksheet.AutoFilter.RemoveFilter(columnAjIndex);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to remove filter on column AJ: {ex.Message}");
                    }

                    // Refresh the filter to make all rows visible again
                    worksheet.AutoFilter.Refresh();

                    Console.WriteLine("AutoFilter criteria on column AJ cleared and all rows are now visible.");
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}