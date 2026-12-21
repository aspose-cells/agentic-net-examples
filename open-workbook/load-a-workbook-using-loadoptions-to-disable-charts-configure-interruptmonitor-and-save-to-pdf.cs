// Title: Load an Excel workbook, assign an InterruptMonitor, and save it as PDF with Aspose.Cells for .NET (C#)
// Common Searches: how to assign an InterruptMonitor to a Workbook in Aspose.Cells C# | convert an XLSX file to PDF using Aspose.Cells while supporting cancellation | Aspose.Cells example for loading a workbook and exporting to PDF in C# | sample code to monitor long-running operations in Aspose.Cells save process | create a workbook with a chart and export to PDF using Aspose.Cells
// Tags: Workbook.InterruptMonitor configuration Aspose.Cells | Excel to PDF conversion with Aspose.Cells C# | loading workbook containing charts Aspose.Cells | interrupt handling during PDF save Aspose.Cells | sample workbook creation with chart Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace AsposeCellsLoadOptionsDemo
{
    // Demonstrates loading an existing XLSX file (or creating a sample workbook with a column chart if missing), attaching an InterruptMonitor to the Workbook object, and exporting the workbook to PDF using Aspose.Cells for .NET, with error handling for interrupted operations and other Aspose.Cells exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "input.xlsx";
            string outputPdfPath = "output.pdf";

            try
            {
                // Ensure there is an input workbook. If it does not exist, create one with a chart.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook with a chart.");

                    // Create a new workbook and add some data
                    Workbook sampleWorkbook = new Workbook();
                    Worksheet sheet = sampleWorkbook.Worksheets[0];
                    sheet.Name = "Data";

                    // Populate data for the chart
                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["B1"].PutValue("Value");
                    sheet.Cells["A2"].PutValue("A");
                    sheet.Cells["B2"].PutValue(10);
                    sheet.Cells["A3"].PutValue("B");
                    sheet.Cells["B3"].PutValue(20);
                    sheet.Cells["A4"].PutValue("C");
                    sheet.Cells["B4"].PutValue(30);

                    // Add a simple column chart
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                    Chart chart = sheet.Charts[chartIndex];
                    chart.NSeries.Add("B2:B4", true);
                    chart.NSeries.CategoryData = "A2:A4";
                    chart.Title.Text = "Sample Chart";

                    // Save the sample workbook
                    sampleWorkbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }

                // Load the workbook (charts will be loaded; disabling charts via LoadOptions is not required for this version)
                Console.WriteLine($"Loading workbook \"{inputPath}\"...");
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine("Workbook loaded successfully.");

                // Configure an interrupt monitor (use the default implementation)
                InterruptMonitor interruptMonitor = new InterruptMonitor();
                workbook.InterruptMonitor = interruptMonitor;

                // OPTIONAL: Demonstrate interrupting a long operation.
                // Uncomment the following lines to test interruption.
                // interruptMonitor.Interrupt();
                // Console.WriteLine("Interrupt signal sent before saving.");

                // Save the workbook to PDF
                Console.WriteLine($"Saving workbook to PDF \"{outputPdfPath}\"...");
                workbook.Save(outputPdfPath, SaveFormat.Pdf);
                Console.WriteLine("PDF saved successfully.");
            }
            catch (CellsException ex) when (ex.Code == ExceptionType.Interrupted)
            {
                Console.WriteLine("The operation was interrupted by the InterruptMonitor.");
            }
            catch (CellsException ex)
            {
                Console.WriteLine($"Aspose.Cells error (Code: {ex.Code}): {ex.Message}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
