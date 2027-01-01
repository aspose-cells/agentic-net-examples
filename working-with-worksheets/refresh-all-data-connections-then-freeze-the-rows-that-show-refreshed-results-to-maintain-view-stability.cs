using System;
using System.IO;
using Aspose.Cells;

namespace RefreshAndFreezeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Refresh all data connections, pivot tables, and charts
                workbook.RefreshAll();

                // Freeze the first row of each worksheet to keep headers visible
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Freeze the first row (row index 0) while keeping all columns unfrozen
                    sheet.FreezePanes(0, 0, 1, 0);
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook refreshed and rows frozen successfully. Saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}