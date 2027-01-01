// Title: How to auto‑fit columns and rows after loading an HTML file into an Aspose.Cells workbook and export with TableCssId in C#
// Common Searches: how to auto fit columns in Aspose.Cells after loading an HTML file using C# | saving a workbook as HTML with a specific TableCssId using Aspose.Cells | adjust row heights automatically in Aspose.Cells when converting HTML to workbook | retain original table styling when exporting HTML from an Aspose.Cells workbook | example code for loading HTML into Aspose.Cells and applying autofit in C#
// Tags: column autofit method Aspose.Cells | row autofit method Aspose.Cells | HtmlLoadOptions for HTML import Aspose.Cells | HtmlSaveOptions TableCssId property | export workbook to HTML Aspose.Cells | preserve table layout Aspose.Cells HTML export

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlAutoFitDemo
{
    // Loads an HTML file into an Aspose.Cells Workbook, auto‑fits all columns and rows in each worksheet, and saves the workbook back to HTML using HtmlSaveOptions with a custom TableCssId to keep the table layout intact.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Resolve input and output file paths
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                string inputHtml = args.Length > 0 ? args[0] : Path.Combine(exeDir, "sample.html");
                string outputHtml = args.Length > 1 ? args[1] : Path.Combine(exeDir, "sample_autofit.html");

                // Validate input file existence
                if (!File.Exists(inputHtml))
                {
                    Console.WriteLine($"Error: Input HTML file not found at '{inputHtml}'.");
                    return;
                }

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(outputHtml);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Load the HTML file into a workbook using default HtmlLoadOptions
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();
                Workbook workbook = new Workbook(inputHtml, loadOptions);
                Console.WriteLine($"Loaded HTML file '{inputHtml}' into workbook. Worksheets count: {workbook.Worksheets.Count}");

                // Auto‑fit all columns and rows in every worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    sheet.AutoFitColumns();

                    int maxRow = sheet.Cells.MaxDataRow;
                    for (int row = 0; row <= maxRow; row++)
                    {
                        sheet.AutoFitRow(row);
                    }

                    Console.WriteLine($"Worksheet '{sheet.Name}' – columns and rows autofitted.");
                }

                // Prepare HTML save options with TableCssId to preserve layout
                HtmlSaveOptions saveOptions = new HtmlSaveOptions
                {
                    TableCssId = "myExportedTable",
                    PresentationPreference = true
                };

                // Save the workbook back to HTML
                workbook.Save(outputHtml, saveOptions);
                Console.WriteLine($"Workbook saved as HTML to '{outputHtml}'. Table CSS ID set to '{saveOptions.TableCssId}'.");
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors and display them.
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
