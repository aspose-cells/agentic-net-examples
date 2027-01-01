// Title: Load an XLSX workbook, find the first chart, and export it to PDF using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells load workbook and get first chart in worksheet | How to export the first chart from an XLSX file to PDF with Aspose.Cells .NET | Retrieve chart object from Excel file using Aspose.Cells C# example | Iterate worksheets to locate charts with Aspose.Cells for .NET | Aspose.Cells chart extraction and PDF conversion code sample
// Tags: workbook chart retrieval Aspose.Cells C# | export chart as PDF Aspose.Cells | first chart detection in XLSX Aspose.Cells | worksheet iteration for chart objects Aspose.Cells | chart properties access Aspose.Cells API

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example loads an XLSX workbook, scans its worksheets to locate the first chart, prints basic chart information, and then exports that chart to a PDF file using Aspose.Cells for .NET.
class Program
{
    static void Main(string[] args)
    {
        // Determine the path of the XLSX file to load.
        // If a command‑line argument is supplied, use it; otherwise default to "input.xlsx".
        string inputPath = "input.xlsx";
        if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
        {
            inputPath = args[0];
        }

        // Verify that the file exists before attempting to load it.
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Search for the first worksheet that contains at least one chart.
            Chart? firstChart = null;
            Worksheet? chartSheet = null;

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                if (sheet.Charts.Count > 0)
                {
                    firstChart = sheet.Charts[0];
                    chartSheet = sheet;
                    break;
                }
            }

            if (firstChart == null || chartSheet == null)
            {
                Console.WriteLine("No chart objects were found in the workbook.");
                return;
            }

            // Output basic information about the retrieved chart.
            Console.WriteLine($"Chart found in worksheet \"{chartSheet.Name}\".");
            Console.WriteLine($"Chart Name    : {firstChart.Name}");
            Console.WriteLine($"Chart Type    : {firstChart.Type}");
            Console.WriteLine($"Chart Title   : {firstChart.Title?.Text ?? "(no title)"}");
            Console.WriteLine($"Series Count  : {firstChart.NSeries.Count}");

            // Export the chart to a PDF file.
            string pdfPath = Path.ChangeExtension(inputPath, ".chart.pdf");
            firstChart.ToPdf(pdfPath);
            Console.WriteLine($"Chart exported to PDF at \"{pdfPath}\".");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors.
            Console.Error.WriteLine($"Exception: {ex.Message}");
        }
    }
}
