using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookScrollBarSettingsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists, otherwise create a new one
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a new workbook.");
                    workbook = new Workbook();
                    // Add some sample data so the file is not empty
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "Sheet1";
                    ws.Cells["A1"].PutValue("Demo");
                    ws.Cells["B1"].PutValue(DateTime.Now);
                }

                // Access workbook settings
                WorkbookSettings settings = workbook.Settings;

                // Hide the horizontal scroll bar
                settings.IsHScrollBarVisible = false;
                Console.WriteLine("Horizontal scroll bar visibility set to false.");

                // Ensure the vertical scroll bar remains visible (default is true)
                settings.IsVScrollBarVisible = true;
                Console.WriteLine("Vertical scroll bar visibility set to true.");

                // Save the workbook
                Console.WriteLine($"Saving workbook to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}