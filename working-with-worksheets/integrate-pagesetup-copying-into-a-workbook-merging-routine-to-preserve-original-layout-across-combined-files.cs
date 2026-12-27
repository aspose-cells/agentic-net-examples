using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookMergerWithPageSetup
{
    class Program
    {
        /// <summary>
        /// Copies supported page‑setup settings from a source PageSetup object to a target PageSetup object.
        /// </summary>
        /// <param name="source">The source PageSetup.</param>
        /// <param name="target">The target PageSetup.</param>
        private static void CopyPageSetup(PageSetup source, PageSetup target)
        {
            if (source == null || target == null) return;

            // Basic layout
            target.PrintArea = source.PrintArea;
            target.PrintTitleRows = source.PrintTitleRows;
            target.PrintTitleColumns = source.PrintTitleColumns;

            // Orientation & paper
            target.Orientation = source.Orientation;
            target.PaperSize = source.PaperSize;
            target.Zoom = source.Zoom;

            // Margins (points)
            target.LeftMargin = source.LeftMargin;
            target.RightMargin = source.RightMargin;
            target.TopMargin = source.TopMargin;
            target.BottomMargin = source.BottomMargin;
            target.HeaderMargin = source.HeaderMargin;
            target.FooterMargin = source.FooterMargin;

            // Centering options
            target.CenterHorizontally = source.CenterHorizontally;
            target.CenterVertically = source.CenterVertically;

            // Fit to page options
            target.FitToPagesTall = source.FitToPagesTall;
            target.FitToPagesWide = source.FitToPagesWide;

            // Print options
            target.PrintGridlines = source.PrintGridlines;
            target.PrintHeadings = source.PrintHeadings;
            target.PrintComments = source.PrintComments;
            target.PrintQuality = source.PrintQuality;
        }

        /// <summary>
        /// Merges multiple workbooks into a single workbook while preserving each worksheet's page‑setup.
        /// </summary>
        /// <param name="outputPath">Path where the merged workbook will be saved.</param>
        /// <param name="inputFiles">Array of input workbook file paths.</param>
        private static void MergeWorkbooks(string outputPath, string[] inputFiles)
        {
            // Create an empty workbook that will hold the merged result.
            Workbook mergedWorkbook = new Workbook();
            // Remove the default sheet that comes with a new workbook.
            mergedWorkbook.Worksheets.Clear();

            foreach (string file in inputFiles)
            {
                if (!File.Exists(file))
                {
                    Console.WriteLine($"Warning: File not found – \"{file}\". Skipping.");
                    continue;
                }

                try
                {
                    Workbook srcWorkbook = new Workbook(file);
                    foreach (Worksheet srcSheet in srcWorkbook.Worksheets)
                    {
                        // Add a copy of the source worksheet to the merged workbook.
                        int newIndex = mergedWorkbook.Worksheets.AddCopy(srcSheet.Name);
                        Worksheet destSheet = mergedWorkbook.Worksheets[newIndex];

                        // Explicitly copy page‑setup settings to guarantee they are preserved.
                        CopyPageSetup(srcSheet.PageSetup, destSheet.PageSetup);
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing \"{file}\": {ex.Message}");
                }
            }

            // If no sheets were added, create a default one so the workbook can be saved.
            if (mergedWorkbook.Worksheets.Count == 0)
            {
                mergedWorkbook.Worksheets.Add("EmptySheet");
            }

            try
            {
                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the merged workbook.
                mergedWorkbook.Save(outputPath);
                Console.WriteLine($"Merged workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save merged workbook: {ex.Message}");
            }
        }

        static void Main(string[] args)
        {
            // Expected usage:
            //   WorkbookMergerWithPageSetup.exe output.xlsx input1.xlsx input2.xlsx ...
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: <output.xlsx> <input1.xlsx> [<input2.xlsx> ...]");
                return;
            }

            string outputPath = args[0];
            string[] inputFiles = new string[args.Length - 1];
            Array.Copy(args, 1, inputFiles, 0, inputFiles.Length);

            try
            {
                MergeWorkbooks(outputPath, inputFiles);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
            }
        }
    }
}