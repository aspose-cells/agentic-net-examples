using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorksheetToHtml
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputFile = "input.xlsx";
            string outputFile = "worksheet.html";

            // Verify that the input file exists
            if (!File.Exists(inputFile))
            {
                Console.Error.WriteLine($"Error: The input file \"{inputFile}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFile);

                // Choose the worksheet to export (first worksheet by default)
                Worksheet worksheet = workbook.Worksheets[0];
                Console.WriteLine($"Exporting worksheet \"{worksheet.Name}\" to HTML.");

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Export only the active worksheet
                    ExportActiveWorksheetOnly = true,

                    // Export grid lines (set to true to keep them)
                    ExportGridLines = true,

                    // Embed CSS in the HTML (set false to separate CSS)
                    ExportWorksheetCSSSeparately = false
                };

                // Save the selected worksheet as HTML
                workbook.Save(outputFile, htmlOptions);

                Console.WriteLine($"Worksheet successfully exported to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}