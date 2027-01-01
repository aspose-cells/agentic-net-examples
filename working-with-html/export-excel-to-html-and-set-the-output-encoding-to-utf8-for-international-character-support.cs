// Title: Convert an Excel workbook to UTF‑8 encoded HTML using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export Excel worksheet to HTML with UTF-8 charset | How to set HTML encoding to UTF-8 when saving a workbook with Aspose.Cells | Aspose.Cells HtmlSaveOptions Encoding property example in .NET | Save Excel file as UTF-8 HTML using Aspose.Cells C# code | Export only the active worksheet to UTF-8 HTML with Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions Encoding | C# export Excel to HTML | UTF-8 HTML output Aspose.Cells | save workbook as HTML .NET | active worksheet HTML export Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace ExportExcelToHtmlUtf8
{
    // The sample loads an Excel workbook with Aspose.Cells, configures HtmlSaveOptions to use UTF‑8 encoding, optionally limits the export to the active worksheet, and saves the result as an HTML file with the same base name, handling missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file. Adjust as needed.
            string excelPath = "input.xlsx";

            // Verify that the source file exists.
            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: The file \"{excelPath}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(excelPath);

                // Create HTML save options.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Set the output encoding to UTF‑8 to support international characters.
                    Encoding = Encoding.UTF8
                };

                // Optional: Export only the active worksheet.
                // htmlOptions.ExportActiveWorksheetOnly = true;

                // Define the output HTML file path.
                string htmlPath = Path.ChangeExtension(excelPath, ".html");

                // Save the workbook as HTML with the specified options.
                workbook.Save(htmlPath, htmlOptions);

                Console.WriteLine($"Successfully exported \"{excelPath}\" to \"{htmlPath}\" with UTF‑8 encoding.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
