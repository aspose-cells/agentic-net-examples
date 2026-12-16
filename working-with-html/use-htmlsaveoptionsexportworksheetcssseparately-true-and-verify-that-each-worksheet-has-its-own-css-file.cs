// Title: Export each worksheet to a separate CSS file using Aspose.Cells HtmlSaveOptions in C#
// Common Searches: C# Aspose.Cells export workbook to HTML with a separate CSS file per worksheet | Aspose.Cells HtmlSaveOptions ExportWorksheetCSSSeparately true example code | How to verify that the number of CSS files matches the worksheet count after HTML export | Clean up previous HTML and CSS output files before saving with Aspose.Cells | Save Excel workbook as HTML with individual stylesheet for each sheet using Aspose.Cells .NET
// Tags: Aspose.Cells HtmlSaveOptions ExportWorksheetCSSSeparately | C# export workbook to HTML with separate CSS per worksheet | verify generated CSS files count matches worksheet count | remove previous HTML and CSS files before Aspose.Cells export | individual stylesheet per worksheet Aspose.Cells HTML output

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlCssDemo
{
    // The example creates a workbook with three worksheets, configures HtmlSaveOptions.ExportWorksheetCSSSeparately = true, saves the workbook as HTML, and then checks that a distinct .css file is produced for each worksheet, while also cleaning any existing HTML/CSS files before execution.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path where the HTML and CSS files will be saved
                string outputHtmlPath = "WorkbookWithSeparateCss.html";

                // Ensure any previous files are removed for a clean run
                CleanupPreviousOutputs(outputHtmlPath);

                // Create a new workbook and add sample data to multiple worksheets
                Workbook workbook = new Workbook();

                // Worksheet 1 (default)
                Worksheet ws1 = workbook.Worksheets[0];
                ws1.Name = "FirstSheet";
                ws1.Cells["A1"].PutValue("Header1");
                ws1.Cells["B1"].PutValue("Header2");
                ws1.Cells["A2"].PutValue("Row1Col1");
                ws1.Cells["B2"].PutValue(123);

                // Worksheet 2
                Worksheet ws2 = workbook.Worksheets.Add("SecondSheet");
                ws2.Cells["A1"].PutValue("Product");
                ws2.Cells["B1"].PutValue("Price");
                ws2.Cells["A2"].PutValue("Apple");
                ws2.Cells["B2"].PutValue(1.99);
                ws2.Cells["A3"].PutValue("Banana");
                ws2.Cells["B3"].PutValue(0.99);

                // Worksheet 3
                Worksheet ws3 = workbook.Worksheets.Add("ThirdSheet");
                ws3.Cells["A1"].PutValue("Country");
                ws3.Cells["B1"].PutValue("Capital");
                ws3.Cells["A2"].PutValue("France");
                ws3.Cells["B2"].PutValue("Paris");
                ws3.Cells["A3"].PutValue("Germany");
                ws3.Cells["B3"].PutValue("Berlin");

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Export a separate CSS file for each worksheet
                    ExportWorksheetCSSSeparately = true,

                    // Export images as separate files (not base64) for easier verification
                    ExportImagesAsBase64 = false,

                    // Keep grid lines visible
                    ExportGridLines = true
                };

                // Save the workbook as HTML using the configured options
                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"Workbook saved to HTML file: {outputHtmlPath}");

                // Verify that a separate CSS file exists for each worksheet
                VerifySeparateCssFiles(outputHtmlPath, workbook.Worksheets.Count);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        private static void CleanupPreviousOutputs(string htmlPath)
        {
            try
            {
                string directory = Path.GetDirectoryName(Path.GetFullPath(htmlPath)) ?? Directory.GetCurrentDirectory();
                string baseFileName = Path.GetFileNameWithoutExtension(htmlPath);

                // Delete the main HTML file if it exists
                string htmlFullPath = Path.Combine(directory, baseFileName + ".html");
                if (File.Exists(htmlFullPath))
                {
                    File.Delete(htmlFullPath);
                }

                // Delete any CSS files that start with the base name
                foreach (string cssFile in Directory.GetFiles(directory, $"{baseFileName}*.css"))
                {
                    File.Delete(cssFile);
                }

                // Delete any image files that start with the base name (e.g., .png, .jpg)
                foreach (string imgFile in Directory.GetFiles(directory, $"{baseFileName}*.*"))
                {
                    string ext = Path.GetExtension(imgFile).ToLowerInvariant();
                    if (ext == ".png" || ext == ".jpg" || ext == ".jpeg" || ext == ".gif")
                    {
                        File.Delete(imgFile);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Warning: Failed to clean previous output files. {ex.Message}");
            }
        }

        /// <param name="htmlPath">Path to the generated HTML file.</param>
        /// <param name="expectedCount">Number of worksheets in the workbook.</param>
        private static void VerifySeparateCssFiles(string htmlPath, int expectedCount)
        {
            try
            {
                string directory = Path.GetDirectoryName(Path.GetFullPath(htmlPath)) ?? Directory.GetCurrentDirectory();
                string baseFileName = Path.GetFileNameWithoutExtension(htmlPath);

                // Collect all CSS files that match the pattern "<baseFileName>*\.css"
                string[] cssFiles = Directory.GetFiles(directory, $"{baseFileName}*.css");

                Console.WriteLine($"Found {cssFiles.Length} CSS file(s) for {expectedCount} worksheet(s).");
                foreach (string cssFile in cssFiles)
                {
                    Console.WriteLine($" - {Path.GetFileName(cssFile)}");
                }

                if (cssFiles.Length != expectedCount)
                {
                    throw new InvalidOperationException(
                        $"Verification failed: Expected {expectedCount} CSS files (one per worksheet), but found {cssFiles.Length}.");
                }

                Console.WriteLine("Verification succeeded: Each worksheet has its own CSS file.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Verification error: {ex.Message}");
                throw;
            }
        }
    }
}
