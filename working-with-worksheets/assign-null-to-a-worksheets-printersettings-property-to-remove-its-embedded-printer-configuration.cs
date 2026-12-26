using System;
using System.IO;
using Aspose.Cells;

namespace RemovePrinterSettingsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the input and output Excel files.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output_without_printer_settings.xlsx";

            try
            {
                // Load the workbook. If the input file does not exist, create a new workbook.
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    // Add some sample data so the file is not empty.
                    Worksheet wsNew = workbook.Worksheets[0];
                    wsNew.Name = "SampleSheet";
                    wsNew.Cells["A1"].PutValue("Demo data");
                    Console.WriteLine("Input file not found. Created a new workbook with a sample sheet.");
                }

                // Access the first worksheet (or any specific worksheet you need).
                Worksheet worksheet = workbook.Worksheets[0];
                Console.WriteLine($"Processing worksheet: \"{worksheet.Name}\".");

                // Remove the embedded printer configuration.
                // The printer settings are accessed via the PageSetup object.
                worksheet.PageSetup.PrinterSettings = null;
                Console.WriteLine("Worksheet.PageSetup.PrinterSettings set to null, removing embedded printer configuration.");

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved without printer settings to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}