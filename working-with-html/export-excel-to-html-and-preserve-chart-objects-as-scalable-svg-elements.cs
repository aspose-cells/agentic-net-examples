// Title: Export an Excel workbook to HTML with charts saved as separate SVG files using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export workbook to HTML with chart images as SVG files | How to save Excel charts as SVG when converting to HTML with Aspose.Cells | C# generate external SVG files for Excel chart objects during HTML export | Aspose.Cells HtmlSaveOptions ExportImagesAsBase64 false example | Convert .xlsx to HTML preserving scalable chart graphics in C#
// Tags: Aspose.Cells HtmlSaveOptions external image export | Excel chart SVG output via Aspose.Cells | C# HTML export preserving chart scalability | Aspose.Cells generate separate SVG chart files | HTML conversion of workbook with vector charts

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

// Loads an existing XLSX file or creates a sample workbook with a line chart, configures HtmlSaveOptions to export images (including charts) as external SVG files, saves the workbook as HTML, and lists any generated SVG chart files for verification.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Determine input and output paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputHtmlPath = args.Length > 1 ? args[1] : "output.html";

            // Load or create a workbook
            Workbook workbook;
            if (File.Exists(inputPath))
            {
                Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                workbook = new Workbook(inputPath);
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook with a chart.");
                workbook = CreateSampleWorkbookWithChart();
                workbook.Save(inputPath);
                Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
            }

            // Configure HTML save options
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Save external images (including chart images) as separate files
                ExportImagesAsBase64 = false
            };

            // Save the workbook as HTML
            Console.WriteLine($"Saving HTML to \"{outputHtmlPath}\"...");
            workbook.Save(outputHtmlPath, htmlOptions);
            Console.WriteLine("Export completed successfully.");

            // List generated SVG files (if any) for verification
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputHtmlPath)) ?? Directory.GetCurrentDirectory();
            string[] svgFiles = Directory.GetFiles(outputDir, "*.svg");
            if (svgFiles.Length > 0)
            {
                Console.WriteLine("Generated SVG chart files:");
                foreach (var file in svgFiles)
                {
                    Console.WriteLine($"  - {Path.GetFileName(file)}");
                }
            }
            else
            {
                Console.WriteLine("No SVG files were generated. Verify that the workbook contains chart objects.");
            }
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }

    private static Workbook CreateSampleWorkbookWithChart()
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        Cells cells = ws.Cells;

        // Sample data
        cells["A1"].PutValue("Year");
        cells["B1"].PutValue("Sales");
        cells["A2"].PutValue(2019);
        cells["A3"].PutValue(2020);
        cells["A4"].PutValue(2021);
        cells["A5"].PutValue(2022);
        cells["B2"].PutValue(4500);
        cells["B3"].PutValue(4900);
        cells["B4"].PutValue(5200);
        cells["B5"].PutValue(6100);

        // Add a line chart
        int chartIndex = ws.Charts.Add(ChartType.Line, 7, 0, 25, 10);
        Chart chart = ws.Charts[chartIndex];
        chart.SetChartDataRange("A1:B5", true);
        chart.Title.Text = "Annual Sales";

        return wb;
    }
}
