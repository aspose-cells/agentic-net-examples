// Title: How to position chart legends at the bottom‑right in Excel workbooks using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set chart legend to bottom right corner | Move Excel chart legend to avoid overlapping data with Aspose.Cells | Programmatically change legend position of all charts in a workbook using Aspose.Cells | C# code to set chart legend position to bottom in .xlsx with Aspose.Cells | Adjust chart legend placement in Aspose.Cells to prevent data overlay
// Tags: Aspose.Cells legend positioning API | C# adjust Excel chart legend location | loop through worksheets and charts Aspose.Cells | enable automatic legend sizing Aspose.Cells | export modified workbook to Xlsx C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SetChartLegendPosition
{
    // The example loads an existing .xlsx workbook, iterates over each worksheet and its charts, sets each chart's legend Position to Bottom, enables automatic legend sizing, and saves the modified workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all charts in the worksheet
                    foreach (Chart chart in sheet.Charts)
                    {
                        Legend legend = chart.Legend;
                        if (legend != null)
                        {
                            // Position the legend at the bottom (closest to bottom‑right)
                            legend.Position = LegendPositionType.Bottom;

                            // Ensure the legend does not overlay the chart data
                            // (IsOverlay property may not be available in some versions, so we skip it)

                            // Let the legend size itself automatically
                            legend.IsAutomaticSize = true;

                            Console.WriteLine($"Adjusted legend for chart \"{chart.Name}\" on sheet \"{sheet.Name}\".");
                        }
                    }
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An exception occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
