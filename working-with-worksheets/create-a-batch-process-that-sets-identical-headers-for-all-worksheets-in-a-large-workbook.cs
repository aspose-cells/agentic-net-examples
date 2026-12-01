// Title: Apply identical left, center, and right page headers to every worksheet in a large XLSX workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set same page header for all worksheets in an XLSX file | batch update worksheet headers with PageSetup.SetHeader in a large workbook | how to apply uniform headers to multiple sheets using Aspose.Cells .NET | save modified workbook safely after changing headers with Aspose.Cells | C# example for setting left, center, right headers across all worksheets
// Tags: Aspose.Cells PageSetup.SetHeader batch worksheet | uniform worksheet headers .NET | apply left center right headers Excel workbook | large XLSX workbook header modification Aspose | safe workbook overwrite temporary file Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace BatchHeaderSetter
{
    // The sample loads an XLSX workbook via a FileStream, defines left, center, and right header strings, iterates through each worksheet to set the headers using PageSetup.SetHeader, and then saves the workbook—either overwriting the original safely with a temporary file or writing to a specified output path.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: BatchHeaderSetter <inputWorkbookPath> [outputWorkbookPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : inputPath;

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file does not exist – \"{inputPath}\"");
                return;
            }

            try
            {
                // Load the workbook using a stream to avoid file lock issues on large files
                using (FileStream fs = new FileStream(inputPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                    using (Workbook workbook = new Workbook(fs, loadOptions))
                    {
                        // Define the header strings (Excel header codes can be used)
                        string leftHeader   = "&\"Arial,Bold\"&12 Company Confidential";
                        string centerHeader = "&\"Calibri,Bold\"&14 Monthly Report";
                        string rightHeader  = "&\"Arial\"&10 Page &P of &N";

                        // Apply the same header to every worksheet
                        foreach (Worksheet sheet in workbook.Worksheets)
                        {
                            // Set left, center and right headers
                            sheet.PageSetup.SetHeader(0, leftHeader);   // 0 = left
                            sheet.PageSetup.SetHeader(1, centerHeader); // 1 = center
                            sheet.PageSetup.SetHeader(2, rightHeader);  // 2 = right
                        }

                        // Save the modified workbook
                        if (string.Equals(Path.GetFullPath(outputPath), Path.GetFullPath(inputPath), StringComparison.OrdinalIgnoreCase))
                        {
                            // Overwrite original safely via a temporary file
                            string tempPath = Path.Combine(Path.GetDirectoryName(outputPath) ?? "", Guid.NewGuid().ToString() + ".tmp");
                            workbook.Save(tempPath, SaveFormat.Xlsx);

                            try
                            {
                                File.Copy(tempPath, outputPath, overwrite: true);
                                File.Delete(tempPath);
                            }
                            catch (Exception ex)
                            {
                                Console.WriteLine("Error while replacing the original file:");
                                Console.WriteLine(ex.Message);
                            }
                        }
                        else
                        {
                            // Ensure the output directory exists
                            string outDir = Path.GetDirectoryName(outputPath);
                            if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                            {
                                Directory.CreateDirectory(outDir);
                            }

                            workbook.Save(outputPath, SaveFormat.Xlsx);
                        }

                        Console.WriteLine($"Headers applied to {workbook.Worksheets.Count} worksheets.");
                        Console.WriteLine($"Workbook saved to \"{outputPath}\".");
                    }
                }
            }
            catch (Exception ex)
            {
                // Report any unexpected errors without swallowing them
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
