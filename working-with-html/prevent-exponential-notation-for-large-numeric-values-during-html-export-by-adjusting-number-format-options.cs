// Title: How to avoid exponential notation for large numbers when exporting to HTML with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export large double values to HTML without scientific notation | set number format to plain decimal for HTMLSaveOptions in Aspose.Cells | avoid exponential notation in HTML output of big numbers using Aspose.Cells .NET | apply custom number format 0 to cells before saving as HTML with Aspose.Cells | Aspose.Cells HTML export large numeric values as text vs number
// Tags: custom number format 0 Aspose.Cells | HTMLSaveOptions plain decimal export | large numeric values HTML export .NET | disable scientific notation Excel to HTML | cell style number format Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;

namespace PreventExponentialNotationHtmlExport
{
    // The example creates a workbook, writes 15‑ to 19‑digit double values into cells, applies a custom number format "0" to force plain decimal representation, configures HtmlSaveOptions, and saves the workbook as HTML, ensuring large numbers appear without scientific (exponential) notation.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Prepare output directory
                string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "Output");
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Path for the generated HTML file
                string htmlPath = Path.Combine(outputDir, "LargeNumbers.html");

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate cells with large numeric values
                double[] largeNumbers = new double[]
                {
                    123456789012345,          // 15 digits
                    1234567890123456,         // 16 digits
                    12345678901234567,        // 17 digits
                    123456789012345678,       // 18 digits
                    1234567890123456789       // 19 digits
                };

                for (int i = 0; i < largeNumbers.Length; i++)
                {
                    // Write the value to column A (A1, A2, ...)
                    Cell cell = sheet.Cells[i, 0];
                    cell.PutValue(largeNumbers[i]);

                    // Apply a custom number format that forces plain decimal representation
                    Style style = cell.GetStyle();
                    style.Custom = "0";
                    cell.SetStyle(style);
                }

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);
                // The custom number format applied to cells will be respected during export.
                // If you prefer exporting values as strings, uncomment the following line:
                // htmlOptions.ExportCellValueAsString = true;

                // Save the workbook as HTML
                workbook.Save(htmlPath, htmlOptions);

                Console.WriteLine("HTML export completed successfully.");
                Console.WriteLine($"File saved at: {htmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during HTML export:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
