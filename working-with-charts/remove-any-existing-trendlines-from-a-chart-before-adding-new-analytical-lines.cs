// Title: How to remove all existing trendlines from Excel charts and add a new linear trendline using Aspose.Cells for .NET (C#)
// Common Searches: C# code to delete all trendlines from an Excel chart with Aspose.Cells | Aspose.Cells remove existing trendlines before adding a new one | clear trendlines in each series of a workbook chart using reflection Aspose.Cells | add linear trendline with equation and R-squared after clearing previous trendlines in .NET | programmatically reset chart trendlines in an Excel file using Aspose.Cells API
// Tags: remove chart trendlines Aspose.Cells C# | add linear trendline Aspose.Cells .NET | clear series trendlines using reflection | Excel chart trendline manipulation Aspose.Cells | update workbook chart trendlines programmatically

using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace RemoveTrendlinesDemo
{
    // The example loads an Excel workbook, iterates through every worksheet and chart, uses reflection to clear any existing Trendlines collection from each series, then adds a new linear trendline (showing equation and R‑squared) to the first series, and finally saves the modified workbook.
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
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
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
                        try
                        {
                            // Remove existing trendlines from each series using reflection
                            foreach (Series series in chart.NSeries)
                            {
                                PropertyInfo trendlinesProp = series.GetType().GetProperty("Trendlines");
                                if (trendlinesProp != null)
                                {
                                    object trendlinesObj = trendlinesProp.GetValue(series);
                                    if (trendlinesObj != null)
                                    {
                                        MethodInfo clearMethod = trendlinesObj.GetType().GetMethod("Clear");
                                        clearMethod?.Invoke(trendlinesObj, null);
                                        Console.WriteLine($"Cleared existing trendlines from series of chart \"{chart.Name}\" on sheet \"{sheet.Name}\".");
                                    }
                                }
                            }

                            // Add a new linear trendline to the first series, if any, using reflection
                            if (chart.NSeries.Count > 0)
                            {
                                Series firstSeries = chart.NSeries[0];
                                PropertyInfo trendlinesProp = firstSeries.GetType().GetProperty("Trendlines");
                                if (trendlinesProp != null)
                                {
                                    object trendlinesObj = trendlinesProp.GetValue(firstSeries);
                                    if (trendlinesObj != null)
                                    {
                                        MethodInfo addMethod = trendlinesObj.GetType().GetMethod("Add", new[] { typeof(TrendlineType) });
                                        if (addMethod != null)
                                        {
                                            object trendline = addMethod.Invoke(trendlinesObj, new object[] { TrendlineType.Linear });
                                            // Set display options via reflection
                                            PropertyInfo displayEqProp = trendline.GetType().GetProperty("DisplayEquation");
                                            PropertyInfo displayRSqProp = trendline.GetType().GetProperty("DisplayRSquared");
                                            displayEqProp?.SetValue(trendline, true);
                                            displayRSqProp?.SetValue(trendline, true);
                                            Console.WriteLine($"Added new linear trendline to series 0 of chart \"{chart.Name}\".");
                                        }
                                    }
                                }
                            }
                            else
                            {
                                Console.WriteLine($"Chart \"{chart.Name}\" on sheet \"{sheet.Name}\" has no series; no trendline added.");
                            }
                        }
                        catch (Exception chartEx)
                        {
                            Console.WriteLine($"Error processing chart \"{chart.Name}\" on sheet \"{sheet.Name}\": {chartEx.Message}");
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
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
