using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetPrinterSettingsLogger
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expects two command‑line arguments:
        ///   1. Path to the input workbook (XLSX, XLS, etc.).
        ///   2. Path where the modified workbook will be saved.
        /// The program removes printer‑related settings from every worksheet,
        /// then logs how many worksheets still lack printer settings.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: WorksheetPrinterSettingsLogger <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Ensure the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" with {workbook.Worksheets.Count} worksheet(s).");

                // Batch removal of printer settings
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    RemovePrinterSettings(sheet);
                }

                // Count worksheets that still lack printer settings
                int lackingCount = 0;
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    if (IsPrinterSettingsMissing(sheet))
                    {
                        lackingCount++;
                    }
                }

                // Log the result
                Console.WriteLine($"Number of worksheets lacking printer settings after removal: {lackingCount}");

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Modified workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }

        /// <summary>
        /// Removes printer‑related settings from a worksheet.
        /// The method resets the PageSetup to its default state.
        /// </summary>
        /// <param name="sheet">The worksheet to process.</param>
        private static void RemovePrinterSettings(Worksheet sheet)
        {
            if (sheet == null) return;

            // Manually reset common printer‑related properties to their defaults
            sheet.PageSetup.PrintArea = string.Empty;
            sheet.PageSetup.PaperSize = PaperSizeType.PaperA4;          // Default paper size
            sheet.PageSetup.Orientation = PageOrientationType.Portrait; // Default orientation
            sheet.PageSetup.FitToPagesWide = 1;                         // Fit to one page wide
            sheet.PageSetup.FitToPagesTall = 0;                         // Automatic height
        }

        /// <summary>
        /// Determines whether a worksheet lacks printer settings.
        /// For the purpose of this example, a worksheet is considered to lack
        /// printer settings when its PrintArea is empty and the PaperSize is the
        /// default A4 size (which Aspose.Cells uses when no explicit setting exists).
        /// </summary>
        /// <param name="sheet">The worksheet to evaluate.</param>
        /// <returns>True if the worksheet appears to have no printer settings; otherwise false.</returns>
        private static bool IsPrinterSettingsMissing(Worksheet sheet)
        {
            if (sheet == null) return true;

            // Empty PrintArea indicates no explicit print area.
            bool printAreaMissing = string.IsNullOrEmpty(sheet.PageSetup.PrintArea);

            // A4 is the default paper size when nothing is set.
            bool paperSizeDefault = sheet.PageSetup.PaperSize == PaperSizeType.PaperA4;

            return printAreaMissing && paperSizeDefault;
        }
    }
}