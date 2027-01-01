using System;
using System.IO;
using Aspose.Cells;

namespace PageSetupCopyDemo
{
    class Program
    {
        /// <summary>
        /// Copies all relevant PageSetup properties from a source PageSetup object to a destination PageSetup object.
        /// </summary>
        /// <param name="source">The PageSetup to copy from.</param>
        /// <param name="target">The PageSetup to copy to.</param>
        private static void CopyPageSetup(PageSetup source, PageSetup target)
        {
            // Basic page layout
            target.PrintArea = source.PrintArea;
            target.PrintTitleRows = source.PrintTitleRows;
            target.PrintTitleColumns = source.PrintTitleColumns;
            target.Orientation = source.Orientation;
            target.PaperSize = source.PaperSize;
            target.Zoom = source.Zoom;

            // Margins (in centimeters)
            target.LeftMargin = source.LeftMargin;
            target.RightMargin = source.RightMargin;
            target.TopMargin = source.TopMargin;
            target.BottomMargin = source.BottomMargin;
            target.HeaderMargin = source.HeaderMargin;
            target.FooterMargin = source.FooterMargin;

            // Header & Footer text (0 = left, 1 = center, 2 = right)
            target.SetHeader(0, source.GetHeader(0));
            target.SetHeader(1, source.GetHeader(1));
            target.SetHeader(2, source.GetHeader(2));

            target.SetFooter(0, source.GetFooter(0));
            target.SetFooter(1, source.GetFooter(1));
            target.SetFooter(2, source.GetFooter(2));

            // Header & Footer pictures (if any)
            // Aspose.Cells does not expose getters for header/footer pictures, so we copy only if the source already has pictures set.
            // This block is kept for completeness; it will simply attempt to set pictures when available.
            for (int i = 0; i < 3; i++)
            {
                // No direct GetHeaderPicture/GetFooterPicture methods; skip copying picture data.
                // If you need to copy pictures, store them externally and use SetHeaderPicture/SetFooterPicture here.
            }

            // Other common settings
            target.CenterHorizontally = source.CenterHorizontally;
            target.CenterVertically = source.CenterVertically;
            target.FitToPagesTall = source.FitToPagesTall;
            target.FitToPagesWide = source.FitToPagesWide;
            target.PrintGridlines = source.PrintGridlines;
            target.PrintHeadings = source.PrintHeadings;
            target.BlackAndWhite = source.BlackAndWhite;
            // Draft property is not available in current Aspose.Cells versions; omitted.
        }

        static void Main(string[] args)
        {
            // Paths – adjust these as needed.
            const string inputFile = "SourceWorkbook.xlsx";
            const string outputFile = "Workbook_With_Copied_PageSetup.xlsx";

            try
            {
                // Verify input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Input file \"{inputFile}\" not found.");
                    return;
                }

                // Load the workbook that contains the source and target worksheets.
                Workbook workbook = new Workbook(inputFile);

                // Choose the source worksheet (e.g., the first worksheet).
                Worksheet sourceWorksheet = workbook.Worksheets[0];
                Console.WriteLine($"Source worksheet: \"{sourceWorksheet.Name}\" (index 0)");

                // Get the source PageSetup.
                PageSetup sourcePageSetup = sourceWorksheet.PageSetup;

                // Loop through all worksheets except the source worksheet and copy the PageSetup.
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    if (i == 0) continue; // Skip the source worksheet.

                    Worksheet targetWorksheet = workbook.Worksheets[i];
                    Console.WriteLine($"Copying PageSetup to worksheet: \"{targetWorksheet.Name}\" (index {i})");

                    try
                    {
                        CopyPageSetup(sourcePageSetup, targetWorksheet.PageSetup);
                        Console.WriteLine("  -> PageSetup copied successfully.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  -> Failed to copy PageSetup to \"{targetWorksheet.Name}\": {ex.Message}");
                    }
                }

                // Ensure the directory for the output file exists.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputFile));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook.
                workbook.Save(outputFile);
                Console.WriteLine($"Workbook saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine("StackTrace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}