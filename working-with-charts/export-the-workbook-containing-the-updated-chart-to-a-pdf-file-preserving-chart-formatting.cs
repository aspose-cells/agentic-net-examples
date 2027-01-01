// Title: Update an Excel chart title and add a series, then export the workbook to PDF preserving chart formatting using Aspose.Cells in C#
// Common Searches: c# Aspose.Cells save Excel workbook with charts as PDF preserving layout | how to modify chart title and add series before PDF export with Aspose.Cells | using PdfSaveOptions OnePagePerSheet to keep chart formatting in C# conversion | export updated chart to PDF from .xlsx file using Aspose.Cells library | Aspose.Cells C# example for chart modification and PDF conversion
// Tags: Aspose.Cells export workbook to PDF | preserve chart formatting Aspose.Cells | PdfSaveOptions OnePagePerSheet C# | modify chart title Aspose.Cells | add data series to chart Aspose.Cells | C# chart PDF conversion Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace ExportChartToPdf
{
    // The sample loads an existing XLSX workbook, updates the first chart's title, adds a new data series, and then saves the workbook as a PDF using PdfSaveOptions with OnePagePerSheet enabled, ensuring the chart's formatting is retained.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input workbook and the output PDF.
            // Adjust these paths as needed for your environment.
            string inputFile = "input.xlsx";
            string outputFile = "output.pdf";

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                    return;
                }

                // Load the workbook that contains the chart.
                Workbook workbook = new Workbook(inputFile);

                // ------------------------------------------------------------
                // Update the first chart in the first worksheet (example changes)
                // ------------------------------------------------------------
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("Error: The workbook does not contain any worksheets.");
                    return;
                }

                Worksheet sheet = workbook.Worksheets[0];

                if (sheet.Charts.Count == 0)
                {
                    Console.WriteLine("Error: No charts found in the first worksheet.");
                    return;
                }

                // Get the first chart.
                Chart chart = sheet.Charts[0];

                try
                {
                    // Example modification: change the chart title.
                    chart.Title.Text = "Updated Chart Title";

                    // Example modification: add a new series (if data range permits).
                    // This assumes that column C (index 2) contains numeric data for the new series.
                    // Adjust the range according to your actual data layout.
                    chart.NSeries.Add("C2:C5", true);
                    chart.NSeries[chart.NSeries.Count - 1].Name = "New Series";
                }
                catch (Exception ex)
                {
                    // If any modification fails, log the warning and continue.
                    Console.WriteLine($"Warning: Chart modification failed – {ex.Message}");
                }

                // ------------------------------------------------------------
                // Save the workbook as PDF while preserving chart formatting.
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Preserve the original layout: one page per worksheet.
                    OnePagePerSheet = true
                };

                // Save the workbook to PDF using the options defined above.
                workbook.Save(outputFile, pdfOptions);

                Console.WriteLine($"Success: Workbook has been exported to PDF at \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors and display them.
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
