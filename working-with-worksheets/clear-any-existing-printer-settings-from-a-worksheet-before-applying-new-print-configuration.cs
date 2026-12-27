using System;
using System.IO;
using Aspose.Cells;

namespace ClearPrinterSettingsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Load existing workbook if it exists; otherwise create a new one
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Input file not found. Created a new workbook.");
                }

                // Work with the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Console.WriteLine($"Working on worksheet: \"{sheet.Name}\".");

                // ------------------------------------------------------------
                // Step 1: Clear existing printer (page setup) settings
                // ------------------------------------------------------------

                // Clear print area and titles
                sheet.PageSetup.PrintArea = string.Empty;
                sheet.PageSetup.PrintTitleRows = string.Empty;
                sheet.PageSetup.PrintTitleColumns = string.Empty;

                // Reset common page setup properties to their defaults
                sheet.PageSetup.LeftMargin = 0.7;   // inches
                sheet.PageSetup.RightMargin = 0.7;
                sheet.PageSetup.TopMargin = 0.75;
                sheet.PageSetup.BottomMargin = 0.75;
                sheet.PageSetup.HeaderMargin = 0.3;
                sheet.PageSetup.FooterMargin = 0.3;
                sheet.PageSetup.Orientation = PageOrientationType.Portrait;
                sheet.PageSetup.PaperSize = PaperSizeType.PaperA4;
                sheet.PageSetup.FitToPagesWide = 1;
                sheet.PageSetup.FitToPagesTall = 0; // 0 = as many as needed

                Console.WriteLine("Existing printer settings cleared.");

                // ------------------------------------------------------------
                // Step 2: Apply new print configuration
                // ------------------------------------------------------------

                sheet.PageSetup.PaperSize = PaperSizeType.PaperA4;
                sheet.PageSetup.Orientation = PageOrientationType.Landscape;

                // Set margins (in inches)
                sheet.PageSetup.LeftMargin = 0.5;
                sheet.PageSetup.RightMargin = 0.5;
                sheet.PageSetup.TopMargin = 0.5;
                sheet.PageSetup.BottomMargin = 0.5;
                sheet.PageSetup.HeaderMargin = 0.3;
                sheet.PageSetup.FooterMargin = 0.3;

                // Fit to 1 page wide, unlimited pages tall
                sheet.PageSetup.FitToPagesWide = 1;
                sheet.PageSetup.FitToPagesTall = 0;

                // Define a print area (e.g., A1:D20)
                sheet.PageSetup.PrintArea = "A1:D20";

                Console.WriteLine("New print configuration applied.");

                // ------------------------------------------------------------
                // Step 3: Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}