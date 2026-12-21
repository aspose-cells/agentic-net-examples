// Title: Set the legend of a PivotChart to the bottom of an XLSX workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells change PivotChart legend to bottom in an existing XLSX file | How to programmatically set PivotChart legend position with Aspose.Cells .NET | Aspose.Cells example for moving PivotChart legend to the bottom | Load workbook, update PivotChart legend placement, and save using Aspose.Cells C# | Set legend placement for PivotChart via PivotOptions in Aspose.Cells
// Tags: pivotchart legend position Aspose.Cells | set chart legend bottom C# | pivotoptions dropzones visible Aspose.Cells | iterate worksheets charts Aspose.Cells | save workbook xlsx Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Pivot;

namespace PivotChartLegendPosition
{
    // The C# program opens an existing XLSX workbook with Aspose.Cells, iterates through all worksheets and charts, identifies PivotCharts via the PivotSource property, sets each chart's legend position to Bottom, optionally makes pivot drop zones visible using PivotOptions, and saves the modified workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Default file names in the executable directory
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                inputPath = Path.Combine(exeDir, "InputWorkbook.xlsx");
                outputPath = Path.Combine(exeDir, "OutputWorkbook.xlsx");
                Console.WriteLine("Usage: PivotChartLegendPosition.exe <input.xlsx> <output.xlsx>");
                Console.WriteLine("No arguments supplied, using default files:");
                Console.WriteLine($"  Input : {inputPath}");
                Console.WriteLine($"  Output: {outputPath}");
            }

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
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
                        // Identify a PivotChart by checking if it has a PivotSource defined
                        if (!string.IsNullOrEmpty(chart.PivotSource))
                        {
                            Console.WriteLine($"Found PivotChart on sheet '{sheet.Name}'.");

                            // Set the legend position to bottom if a legend exists
                            if (chart.Legend != null)
                            {
                                chart.Legend.Position = LegendPositionType.Bottom;
                                Console.WriteLine("Legend position set to Bottom.");
                            }
                            else
                            {
                                Console.WriteLine("Warning: Chart does not have a Legend object.");
                            }

                            // Make pivot drop zones visible (optional)
                            PivotOptions pivotOptions = chart.PivotOptions;
                            pivotOptions.DropZonesVisible = true;
                        }
                    }
                }

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
