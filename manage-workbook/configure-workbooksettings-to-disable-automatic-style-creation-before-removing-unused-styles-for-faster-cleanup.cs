// Title: Disable automatic style creation and remove unused styles in an Excel workbook with Aspose.Cells for .NET
// Common Searches: how to prevent Aspose.Cells from auto‑creating custom number formats before calling RemoveUnusedStyles in C# | C# Aspose.Cells speed up style cleanup by setting WorkbookSettings.CheckCustomNumberFormat | remove unreferenced cell styles from an XLSX file using Aspose.Cells .NET API | optimize Excel workbook style removal performance with Aspose.Cells settings
// Tags: WorkbookSettings.CheckCustomNumberFormat configuration | Aspose.Cells style cleanup optimization | disable auto creation of custom number formats | clean Excel workbook unused styles .NET | performance tuning RemoveUnusedStyles

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookStyleCleanupDemo
{
    // The example loads an XLSX workbook, disables automatic custom number‑format creation via WorkbookSettings.CheckCustomNumberFormat, removes all styles that are not referenced by any cell with RemoveUnusedStyles(), and saves the cleaned file, resulting in faster style cleanup.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook (replace with your actual file)
            string inputPath = "input.xlsx";
            // Path for the cleaned workbook
            string outputPath = "output_cleaned.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // ------------------------------------------------------------
                // Configure WorkbookSettings to improve the speed of style cleanup
                // ------------------------------------------------------------
                // The older AutoCreateCustomNumberFormats property is not available in recent versions.
                // Disabling checks for custom number formats can also reduce overhead.
                workbook.Settings.CheckCustomNumberFormat = false;

                // Remove all styles that are not referenced by any cell.
                workbook.RemoveUnusedStyles();

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the cleaned workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully cleaned unused styles and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
