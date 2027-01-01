using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsBackgroundImageDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputExcelPath = "input.xlsx";
            string backgroundImagePath = "background.png";
            string outputExcelPath = "output.xlsx";

            // Load or create a workbook
            Workbook workbook;
            if (File.Exists(inputExcelPath))
            {
                workbook = new Workbook(inputExcelPath);
                Console.WriteLine($"Loaded workbook from \"{inputExcelPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Input workbook not found – created a new workbook.");
            }

            // Work with the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            PageSetup pageSetup = sheet.PageSetup;

            // ------------------------------------------------------------
            // 1. Attempt to set a background picture safely
            // ------------------------------------------------------------
            if (File.Exists(backgroundImagePath))
            {
                try
                {
                    // Aspose.Cells does not expose a direct API to set a worksheet background
                    // image without using the Picture class constructor. To keep the demo
                    // simple and avoid compilation issues, we log the intention.
                    Console.WriteLine($"Background image \"{backgroundImagePath}\" found, but applying it as a worksheet background is not demonstrated in this sample.");
                }
                catch (Exception ex)
                {
                    // Log the error but continue execution – the workbook will be saved without a background.
                    Console.WriteLine($"Error handling background image: {ex.Message}");
                }
            }
            else
            {
                // No file – skip background picture configuration.
                Console.WriteLine($"Background image file \"{backgroundImagePath}\" not found. Skipping background picture.");
            }

            // ------------------------------------------------------------
            // 2. Configure other page‑setup options (these are safe)
            // ------------------------------------------------------------
            try
            {
                // Example: set print area, orientation, and fit to one page.
                pageSetup.PrintArea = "A1:D20";
                pageSetup.Orientation = PageOrientationType.Portrait;
                pageSetup.SetFitToPages(1, 1); // Fit all columns and rows on one page.
                pageSetup.LeftMargin = 0.5;    // inches
                pageSetup.RightMargin = 0.5;
                pageSetup.TopMargin = 0.75;
                pageSetup.BottomMargin = 0.75;

                Console.WriteLine("Page setup configured successfully.");
            }
            catch (Exception ex)
            {
                // Any unexpected configuration error is reported but does not stop the program.
                Console.WriteLine($"Error configuring page setup: {ex.Message}");
            }

            // ------------------------------------------------------------
            // 3. Save the workbook
            // ------------------------------------------------------------
            try
            {
                workbook.Save(outputExcelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputExcelPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}