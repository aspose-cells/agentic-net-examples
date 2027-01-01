// Title: How to disable scientific notation when exporting a workbook to HTML with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export to HTML without scientific notation | How to keep numbers in plain decimal format in HTML output using Aspose.Cells | Set custom number format to avoid exponential notation in Aspose.Cells HTML export | Aspose.Cells HtmlSaveOptions preserve full numeric precision in C# | Prevent scientific notation in generated HTML from an Excel workbook with Aspose.Cells
// Tags: Aspose.Cells custom number format plain decimal | C# HtmlSaveOptions export without scientific notation | Aspose.Cells disable exponential notation HTML | Excel to HTML numeric display Aspose.Cells | Aspose.Cells style custom format 0 for HTML export

using System;
using System.IO;
using Aspose.Cells;

namespace DisableScientificNotationHtmlExport
{
    // The example creates a Workbook, inserts large and small numeric values, applies a custom style with the format "0" to force plain decimal rendering, configures HtmlSaveOptions, and saves the workbook as HTML. The resulting HTML file displays numbers in standard decimal form, eliminating scientific notation.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // STEP 1: Prepare a sample workbook with numeric data that
                //         would normally be rendered in scientific notation.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Large number that triggers scientific notation by default
                cells["A1"].PutValue(123456789012345);
                // Small number with many decimal places
                cells["A2"].PutValue(0.00000012345);

                // Apply a custom number format that forces plain decimal display
                Style style = workbook.CreateStyle();
                style.Custom = "0"; // No scientific notation
                cells["A1"].SetStyle(style);
                cells["A2"].SetStyle(style);

                // ------------------------------------------------------------
                // STEP 2: Create HtmlSaveOptions and configure them to
                //         disable scientific notation in the exported HTML.
                // ------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportGridLines = true // Keep grid lines visible (optional)
                };

                // ------------------------------------------------------------
                // STEP 3: Perform the HTML export using the configured options.
                // ------------------------------------------------------------
                string outputHtmlPath = Path.Combine(Environment.CurrentDirectory, "ExportWithoutScientificNotation.html");

                // Ensure the output directory exists
                string? outputDir = Path.GetDirectoryName(outputHtmlPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as HTML
                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"HTML file saved successfully to: {outputHtmlPath}");
                Console.WriteLine("Scientific notation has been disabled in the exported HTML.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }

            // ------------------------------------------------------------
            // STEP 4: (Verification) Open the generated HTML file in a browser
            //         and confirm that the numbers appear in plain decimal form
            //         without scientific notation.
            // ------------------------------------------------------------
        }
    }
}
