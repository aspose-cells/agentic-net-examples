// Title: Disable scientific notation for large numbers when exporting a workbook to HTML using Aspose.Cells in C#
// Common Searches: Aspose.Cells C# export workbook to HTML without scientific notation | How to avoid scientific notation for large numbers in Aspose.Cells HTML export | Save Excel as HTML in C# and display numbers as plain text | HtmlSaveOptions settings to keep numbers from using exponential format | Convert double values to string before saving to HTML with Aspose.Cells .NET
// Tags: Aspose.Cells HTML export plain text numbers | HtmlSaveOptions prevent exponential format | C# convert large numeric values to string for HTML | Aspose.Cells HTML numeric formatting options | disable grid lines Aspose.Cells HTML export | store numbers as text Aspose.Cells HTML output

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlScientificNotationDemo
{
    // The example creates a workbook, writes large numeric values as formatted strings to avoid scientific notation, configures HtmlSaveOptions (including disabling grid lines), ensures the output directory exists, and saves the workbook as an HTML file with the specified options.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output HTML file
            string outputHtmlPath = "ScientificNotationDisabled.html";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and add sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Header
                sheet.Cells["A1"].PutValue("Number");
                sheet.Cells["B1"].PutValue("Description");

                // Numbers that would normally be displayed in scientific notation
                double[] largeNumbers = new double[]
                {
                    1234567890123,          // 1.234567890123E+12
                    0.000000123456,         // 1.23456E-07
                    9876543210987654321,    // 9.876543210987654E+18
                    1.23e-10,               // 1.23E-10
                    5.6789e+20              // 5.6789E+20
                };

                for (int i = 0; i < largeNumbers.Length; i++)
                {
                    // Store the number as text to prevent scientific notation in HTML
                    sheet.Cells[i + 2, 0].PutValue(largeNumbers[i].ToString("0"));
                    sheet.Cells[i + 2, 1].PutValue("Large number " + (i + 1));
                }

                // ------------------------------------------------------------
                // 2. Configure HtmlSaveOptions (no scientific notation needed)
                // ------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Optional: make the output more readable by disabling grid lines export
                    ExportGridLines = false
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputHtmlPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // ------------------------------------------------------------
                // 3. Save the workbook as HTML using the configured options
                // ------------------------------------------------------------
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine($"Workbook successfully saved to '{outputHtmlPath}'.");
                Console.WriteLine("Open the HTML file in a browser to verify that large numbers are displayed without scientific notation.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the HTML file:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
