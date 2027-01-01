// Title: Enable leader lines on the first chart of an existing XLSX workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set HasLeaderLines true for chart series in a loaded workbook | how to turn on leader lines for a pie chart with Aspose.Cells .NET | modify chart series to show leader lines in an existing XLSX file using Aspose.Cells | Aspose.Cells enable leader lines for the first chart after opening a workbook | C# code to display leader lines on chart series in Excel with Aspose.Cells
// Tags: Aspose.Cells enable chart leader lines C# | set HasLeaderLines property Aspose.Cells | modify first chart series Aspose.Cells | load existing XLSX workbook Aspose.Cells | save workbook with updated chart Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace LeaderLineDemo
{
    // The example loads an existing XLSX workbook, accesses the first worksheet's first chart, enables leader lines for each series by setting the HasLeaderLines property to true, and saves the modified workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output_modified.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file '{inputPath}' not found. Please ensure the file exists.");
                    return;
                }

                // Load the existing workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded from '{inputPath}'.");

                // Get the first worksheet (you can change the index or name as required)
                Worksheet worksheet = workbook.Worksheets[0];
                Console.WriteLine($"Using worksheet: '{worksheet.Name}'.");

                // Ensure the worksheet contains at least one chart
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("No charts found in the worksheet. Exiting.");
                    return;
                }

                // Retrieve the first chart
                Chart chart = worksheet.Charts[0];
                Console.WriteLine($"First chart type: {chart.Type}.");

                // Leader lines are applicable to certain chart types (e.g., Pie, Doughnut, Radar).
                // Enable leader lines for each series where supported.
                foreach (Series series in chart.NSeries)
                {
                    // Enable leader lines
                    series.HasLeaderLines = true;
                    Console.WriteLine($"Enabled leader lines for series '{series.Name}'.");
                    
                    // Note: Formatting of leader lines (width, color, dash style) is not available
                    // in the current Aspose.Cells version used. Only the visibility can be set.
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with modified leader lines to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
