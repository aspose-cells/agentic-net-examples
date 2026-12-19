// Title: Generate HTML from an Excel workbook with a separate CSS stylesheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export Excel to HTML with external CSS file | How to save workbook as HTML without inline styles using Aspose.Cells | Aspose.Cells HtmlSaveOptions ExportWorksheetCSSSeparately example in .NET | Create separate CSS file when converting Excel to HTML with Aspose.Cells C# | Export Excel worksheet styles to .css using Aspose.Cells HTML export
// Tags: Aspose.Cells HtmlSaveOptions ExportWorksheetCSSSeparately | C# generate external CSS during HTML export | Excel to HTML conversion without inline styles | separate stylesheet creation using Aspose.Cells | HTML export of workbook with linked CSS file

using System;
using System.IO;
using Aspose.Cells;

namespace ExcelToHtmlWithSeparateCss
{
    // The sample loads an existing Excel workbook, configures HtmlSaveOptions with ExportWorksheetCSSSeparately set to true, and saves the workbook as an HTML file. Aspose.Cells automatically generates a matching .css file containing the worksheet styles, allowing the HTML to reference an external stylesheet instead of using inline CSS. The code also checks for the CSS file's presence and reports success or warnings, handling any exceptions that may occur.
    class Program
    {
        static void Main(string[] args)
        {
            // Input Excel file (must exist in the same folder as the executable or provide a full path)
            const string inputFilePath = "input.xlsx";

            // Desired output HTML file name
            const string outputHtmlPath = "output.html";

            // Validate input file existence
            if (!File.Exists(inputFilePath))
            {
                Console.WriteLine($"Error: Input file \"{inputFilePath}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFilePath);

                // Configure HTML save options to generate a separate CSS file
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export CSS for the worksheet(s) into an external .css file instead of inline styles
                    ExportWorksheetCSSSeparately = true,

                    // Optional: give the CSS file a specific name (if the property exists in the version you use)
                    // CssFileName = "output.css"
                };

                // Save the workbook as HTML using the configured options
                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"HTML file saved successfully to \"{outputHtmlPath}\".");

                // The CSS file is generated with the same base name but .css extension
                string cssFilePath = Path.ChangeExtension(outputHtmlPath, ".css");
                if (File.Exists(cssFilePath))
                {
                    Console.WriteLine($"Separate CSS file generated at \"{cssFilePath}\".");
                }
                else
                {
                    Console.WriteLine("Warning: CSS file was not generated. Verify that the Aspose.Cells version supports ExportWorksheetCSSSeparately.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while exporting to HTML:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
