// Title: Convert HTML tables with colspan and rowspan into merged cells in an Excel worksheet using Aspose.Cells for .NET
// Common Searches: asp.net convert html table with colspan and rowspan to merged cells in excel using aspose.cells | c# load html file and preserve merged cells when exporting to xlsx with aspose | using HtmlLoadOptions to keep table spans as merged ranges in an Aspose.Cells workbook | convert html to xlsx while maintaining colspan/rowspan as merged cells c# | asp.net core html to excel conversion merged cells Aspose.Cells example
// Tags: Aspose.Cells HtmlLoadOptions colspan rowspan | HTML table to Excel merged cells conversion | C# preserve table spans when exporting to XLSX | enumerate merged ranges in Aspose.Cells workbook | load HTML as workbook with merged areas

using System;
using System.IO;
using Aspose.Cells;

namespace HtmlTableToMergedCells
{
    // A C# console utility that takes an input HTML file and an output XLSX path, uses Aspose.Cells HtmlLoadOptions to load the HTML so that colspan and rowspan attributes become merged cells, optionally lists the merged ranges in each worksheet, creates the output directory if needed, and saves the workbook as an Excel file while handling errors gracefully.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: HtmlTableToMergedCells <inputHtmlPath> <outputExcelPath>");
                return;
            }

            string htmlPath = args[0];
            string excelPath = args[1];

            // Verify that the HTML file exists
            if (!File.Exists(htmlPath))
            {
                Console.WriteLine($"Error: The HTML file \"{htmlPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the HTML file using HtmlLoadOptions.
                // HtmlLoadOptions ensures that table structures, including colspan and rowspan,
                // are interpreted and converted into merged cells in the resulting worksheet.
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();

                // Create a workbook directly from the HTML file.
                Workbook workbook = new Workbook(htmlPath, loadOptions);

                // Optional: iterate through worksheets and display merged ranges for verification.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Worksheet: {sheet.Name}");
                    // Cells.GetMergedAreas() returns an array of CellArea objects.
                    CellArea[] mergedAreas = sheet.Cells.GetMergedAreas();
                    foreach (CellArea area in mergedAreas)
                    {
                        Console.WriteLine($"  Merged Range: {area.StartRow},{area.StartColumn} to {area.EndRow},{area.EndColumn}");
                    }
                }

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(excelPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook to the specified Excel file.
                workbook.Save(excelPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully converted \"{htmlPath}\" to \"{excelPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
