using System;
using System.IO;
using Aspose.Cells;

namespace RemovePrinterSettingsDemo
{
    class Program
    {
        // Path to the source workbook (can be an existing file or will be created if missing)
        private const string SourceFilePath = "input.xlsx";

        // Path where the cleaned workbook will be saved
        private const string CleanedFilePath = "output_cleaned.xlsx";

        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Load or create a workbook
                // ------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(SourceFilePath))
                {
                    Console.WriteLine($"Loading workbook from \"{SourceFilePath}\"...");
                    workbook = new Workbook(SourceFilePath);
                }
                else
                {
                    Console.WriteLine($"Source file not found. Creating a new workbook and saving to \"{SourceFilePath}\"...");
                    workbook = new Workbook();

                    // Add some sample data so the file is not empty
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Cells["A1"].PutValue("Item");
                    ws.Cells["B1"].PutValue("Price");
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue(2.5);
                    ws.Cells["A3"].PutValue("Orange");
                    ws.Cells["B3"].PutValue(1.8);
                    ws.Cells["A4"].PutValue("Total:");
                    ws.Cells["B4"].Formula = "=SUM(B2:B3)";
                    workbook.CalculateFormula();
                    workbook.Save(SourceFilePath, SaveFormat.Xlsx);
                }

                // ------------------------------------------------------------
                // 2. (Optional) Set some printer‑related settings to demonstrate they can be cleared
                // ------------------------------------------------------------
                Console.WriteLine("Setting a printer‑related option (PaperSize) to simulate existing printer settings...");
                // PaperSize is a printer‑related setting stored in WorkbookSettings
                workbook.Settings.PaperSize = PaperSizeType.PaperA4;

                // ------------------------------------------------------------
                // 3. Remove printer settings
                // ------------------------------------------------------------
                Console.WriteLine("Removing printer settings from the workbook...");

                // Reset workbook‑level printer settings to defaults
                workbook.Settings.PaperSize = PaperSizeType.PaperA4; // default value – Excel will use the system default printer

                // Reset each worksheet's PageSetup printer settings to defaults
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // The most common printer‑related property is PaperSize; reset it to the default (A4)
                    sheet.PageSetup.PaperSize = PaperSizeType.PaperA4;

                    // If other printer‑related properties need resetting, add them here, e.g.:
                    // sheet.PageSetup.PrintQuality = PrintQualityType.PrintQualityDraft;
                    // sheet.PageSetup.PrintResolution = PrintResolutionType.PrintResolutionDraft;
                }

                // ------------------------------------------------------------
                // 4. Save the cleaned workbook
                // ------------------------------------------------------------
                Console.WriteLine($"Saving the cleaned workbook to \"{CleanedFilePath}\"...");
                workbook.Save(CleanedFilePath, SaveFormat.Xlsx);

                // ------------------------------------------------------------
                // 5. Validate that printer settings are cleared
                // ------------------------------------------------------------
                Console.WriteLine("Reloading the saved workbook to verify printer settings have been cleared...");
                Workbook reloaded = new Workbook(CleanedFilePath);

                bool printerSettingsCleared = true;

                // Verify workbook‑level printer settings
                if (reloaded.Settings.PaperSize != PaperSizeType.PaperA4)
                {
                    printerSettingsCleared = false;
                    Console.WriteLine($"  WorkbookSettings.PaperSize is {reloaded.Settings.PaperSize}, expected PaperA4.");
                }

                // Verify each worksheet's PageSetup has default values
                foreach (Worksheet sheet in reloaded.Worksheets)
                {
                    if (sheet.PageSetup.PaperSize != PaperSizeType.PaperA4)
                    {
                        printerSettingsCleared = false;
                        Console.WriteLine($"  Worksheet \"{sheet.Name}\" PageSetup.PaperSize is {sheet.PageSetup.PaperSize}, expected PaperA4.");
                    }
                }

                if (printerSettingsCleared)
                {
                    Console.WriteLine("Validation succeeded: printer settings have been cleared.");
                    Console.WriteLine("You can now open the file in Microsoft Excel – it should not prompt for a default printer.");
                }
                else
                {
                    Console.WriteLine("Validation failed: some printer settings remain. Review the reset logic.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}