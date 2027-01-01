// Title: Export an Excel workbook with a Gantt chart to PDF while preserving chart layout using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export Excel Gantt chart to PDF preserving sheet dimensions | How to keep Gantt chart layout when saving workbook as PDF with Aspose.Cells | PdfSaveOptions OnePagePerSheet false example for Gantt chart export in .NET | Export Excel workbook containing Gantt chart to PDF using Aspose.Cells API | Aspose.Cells C# save workbook as PDF without scaling Gantt chart
// Tags: Aspose.Cells PDF export with chart layout preservation | PdfSaveOptions OnePagePerSheet false usage | C# export Gantt chart to PDF | Excel workbook to PDF conversion Aspose.Cells | preserve Excel chart dimensions during PDF conversion

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportGanttChartToPdf
{
    // The example loads an Excel file that contains a Gantt chart, recalculates formulas to ensure the chart reflects the latest data, configures PdfSaveOptions with OnePagePerSheet set to false to retain the original sheet dimensions, and saves the workbook as a PDF while handling any exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths – adjust as needed or pass via command‑line arguments.
            string inputFile = "GanttChart.xlsx";
            string outputFile = "GanttChart.pdf";

            try
            {
                // Verify that the input workbook exists.
                if (!File.Exists(inputFile))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                    return;
                }

                // Load the workbook that contains the Gantt chart.
                Workbook workbook = new Workbook(inputFile);

                // Ensure formulas are up‑to‑date so the chart reflects the latest data.
                workbook.CalculateFormula();

                // Configure PDF save options.
                // OnePagePerSheet = false preserves the original sheet dimensions (important for Gantt charts).
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false
                    // Additional options (e.g., Compliance) can be set here if required.
                };

                // Save the workbook as PDF using the configured options.
                workbook.Save(outputFile, pdfOptions);

                Console.WriteLine($"Successfully exported \"{inputFile}\" to PDF as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                // Output full exception details – never hide failures.
                Console.Error.WriteLine("An error occurred while exporting the Gantt chart to PDF:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}
