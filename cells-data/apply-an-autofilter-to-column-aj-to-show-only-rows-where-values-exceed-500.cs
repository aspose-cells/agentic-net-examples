using System;
using System.IO;
using Aspose.Cells;

namespace AutoFilterExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            // Load existing workbook if it exists; otherwise create a sample workbook
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load '{inputPath}': {ex.Message}");
                    Console.WriteLine("A sample workbook will be created instead.");
                }
            }

            if (workbook == null)
            {
                try
                {
                    // Create a new workbook with sample data in column AJ
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "Data";

                    // Header in AJ1
                    ws.Cells["AJ1"].PutValue("Amount");

                    // Populate rows 2-11 with random numbers between 100 and 1000
                    Random rnd = new Random();
                    for (int row = 2; row <= 11; row++)
                    {
                        int value = rnd.Next(100, 1001);
                        ws.Cells[row, 35].PutValue(value); // Column AJ (zero‑based index 35)
                    }

                    // Save the sample workbook so the user can see the source data
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error creating sample workbook: {ex.Message}");
                    return;
                }
            }

            try
            {
                // Work with the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Determine the last row that contains data in column AJ (zero‑based)
                int lastDataRow = worksheet.Cells.MaxDataRow;
                if (lastDataRow < 1) lastDataRow = 1; // Ensure at least the header row exists

                // Define the AutoFilter range (including header row)
                // Example: "AJ1:AJ10"
                string filterRange = $"AJ1:AJ{lastDataRow + 1}";
                worksheet.AutoFilter.Range = filterRange;

                // Apply filter: show only rows where the value in column AJ > 500
                // Use criteria string ">500"
                worksheet.AutoFilter.Filter(35, ">500");

                // Refresh the filter to apply changes
                worksheet.AutoFilter.Refresh();

                // Save the filtered workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Filtered workbook saved as '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Runtime error: {ex.Message}");
            }
        }
    }
}