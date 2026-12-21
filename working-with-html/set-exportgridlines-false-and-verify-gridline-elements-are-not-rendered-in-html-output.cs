// Title: How to export an Aspose.Cells workbook to HTML without gridlines and verify the output in C#
// Common Searches: C# Aspose.Cells export workbook to HTML without gridlines | how to set ExportGridLines false in Aspose.Cells HtmlSaveOptions | sample code to verify gridline CSS is not present after HTML export | check generated HTML for border styles when using Aspose.Cells | disable cell borders in HTML output using Aspose.Cells .NET
// Tags: Aspose.Cells HtmlSaveOptions ExportGridLines false | disable gridlines in HTML export C# | verify absence of border CSS in Aspose.Cells HTML output | export workbook to HTML without cell borders | C# Aspose.Cells HTML export gridline removal

using System;
using System.IO;
using Aspose.Cells;

namespace ExportGridLinesDemo
{
    // The example creates a Workbook, fills it with sample data, configures HtmlSaveOptions with ExportGridLines set to false, saves the workbook as an HTML file, then reads the generated HTML to confirm that no border CSS (gridline styles) is present, reporting pass or fail.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the generated HTML file
            string htmlPath = "ExportGridLinesDemo.html";

            try
            {
                // 1. Create a new workbook and populate it with sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Fill some cells with data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(1.20);
                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(0.80);
                cells["A4"].PutValue("Cherry");
                cells["B4"].PutValue(2.50);

                // 2. Configure HTML save options (using HtmlSaveOptions from Aspose.Cells)
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Explicitly set ExportGridLines to false (default is false, but set for clarity)
                    ExportGridLines = false,
                    // Optional: make the HTML more readable
                    Encoding = System.Text.Encoding.UTF8
                };

                // 3. Save the workbook as HTML using the configured options
                workbook.Save(htmlPath, htmlOptions);
                Console.WriteLine($"Workbook saved to HTML at: {Path.GetFullPath(htmlPath)}");

                // 4. Verify that gridline elements are not present in the generated HTML
                if (File.Exists(htmlPath))
                {
                    string htmlContent = File.ReadAllText(htmlPath);

                    // Simple verification: look for CSS border definitions that Aspose.Cells uses for gridlines.
                    // When ExportGridLines is true, cells contain style like "border:1px solid #C0C0C0;"
                    bool containsBorderStyle = htmlContent.IndexOf("border:", StringComparison.OrdinalIgnoreCase) >= 0;

                    if (containsBorderStyle)
                    {
                        Console.WriteLine("Verification FAILED: Gridline styles were found in the HTML output.");
                    }
                    else
                    {
                        Console.WriteLine("Verification PASSED: No gridline styles detected in the HTML output.");
                    }
                }
                else
                {
                    Console.WriteLine("Verification FAILED: HTML file was not created.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
