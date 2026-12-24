using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsMemorySettingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input XLSX file (replace with your actual file path)
            string inputPath = "input.xlsx";
            // Path to the output XLSX file
            string outputPath = "output.xlsx";

            try
            {
                Workbook workbook;

                // Load the workbook if the input file exists; otherwise create a new workbook
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook.");
                    workbook = new Workbook();
                    // Add some sample data to make the workbook non‑empty
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Cells["A1"].PutValue("Sample");
                    sheet.Cells["B1"].PutValue(DateTime.Now);
                }

                // Set the memory usage option to Normal for faster processing of a small file
                // This uses the MemorySetting enum defined in Aspose.Cells
                workbook.Settings.MemorySetting = MemorySetting.Normal;
                Console.WriteLine("Workbook memory setting set to Normal.");

                // Perform a simple operation to demonstrate that the workbook is usable
                // For example, calculate all formulas (if any)
                workbook.CalculateFormula();
                Console.WriteLine("Formulas calculated (if any).");

                // Save the workbook to the output path
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\" with Normal memory setting.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}