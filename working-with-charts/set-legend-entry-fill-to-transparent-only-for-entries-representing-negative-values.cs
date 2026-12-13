// Title: How to make legend entries transparent for series with negative values in an Aspose.Cells column chart (C#)
// Common Searches: Aspose.Cells C# set legend entry background to transparent for negative series | C# chart legend entry transparent when series contains negative numbers Aspose.Cells | How to hide legend fill for negative values in a column chart using Aspose.Cells | Aspose.Cells conditional formatting of legend entries based on data values C# | Make legend text no fill for series with negative data in Aspose.Cells chart
// Tags: legendentry backgroundmode transparent Aspose.Cells | detect negative values in chart series C# | conditional legend formatting Aspose.Cells | column chart series negative detection Aspose.Cells | istextnofill legend entry Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using AsposeRange = Aspose.Cells.Range;

namespace LegendEntryTransparentDemo
{
    // The example creates a workbook, adds positive and negative data, builds a column chart, then loops through each series to check for negative values. For series that contain negatives, it accesses the series' LegendEntry, sets BackgroundMode to Transparent, enables IsTextNoFill, and saves the file as LegendNegativeTransparent.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data
                // Column A – Categories
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");

                // Column B – Series 1 (contains negative values)
                sheet.Cells["B1"].PutValue("Series 1");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(-80);
                sheet.Cells["B4"].PutValue(150);
                sheet.Cells["B5"].PutValue(-30);

                // Column C – Series 2 (all positive values)
                sheet.Cells["C1"].PutValue("Series 2");
                sheet.Cells["C2"].PutValue(90);
                sheet.Cells["C3"].PutValue(110);
                sheet.Cells["C4"].PutValue(130);
                sheet.Cells["C5"].PutValue(70);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Add the two series to the chart
                chart.NSeries.Add("B2:B5", true); // Series 1
                chart.NSeries[0].Name = "Series 1";

                chart.NSeries.Add("C2:C5", true); // Series 2
                chart.NSeries[1].Name = "Series 2";

                // Set category (X‑axis) data
                chart.NSeries.CategoryData = "A2:A5";

                // Iterate over each series and set the legend entry background to transparent
                // if the series contains any negative value.
                for (int i = 0; i < chart.NSeries.Count; i++)
                {
                    bool containsNegative = false;

                    // Get the data range of the series (e.g., "B2:B5")
                    string valuesRange = chart.NSeries[i].Values;

                    // Create a range object to iterate through the cells
                    AsposeRange range = sheet.Cells.CreateRange(valuesRange);

                    foreach (Cell cell in range)
                    {
                        if (cell.Value != null &&
                            double.TryParse(cell.Value.ToString(), out double val) &&
                            val < 0)
                        {
                            containsNegative = true;
                            break;
                        }
                    }

                    if (containsNegative)
                    {
                        // Access the legend entry for this series
                        LegendEntry legendEntry = chart.NSeries[i].LegendEntry;

                        // Make the background of the legend entry transparent
                        legendEntry.BackgroundMode = BackgroundMode.Transparent;

                        // Optionally, also remove any fill from the legend text itself
                        legendEntry.IsTextNoFill = true;

                        Console.WriteLine($"Series \"{chart.NSeries[i].Name}\" contains negative values – legend entry set to transparent.");
                    }
                    else
                    {
                        Console.WriteLine($"Series \"{chart.NSeries[i].Name}\" has no negative values – legend entry left unchanged.");
                    }
                }

                // Save the workbook
                string outputPath = "LegendNegativeTransparent.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
