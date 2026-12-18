// Title: C# example: iterate all sparkline groups in an Excel workbook and collect each sparkline's average value using Aspose.Cells
// Common Searches: how to loop through sparkline groups and get average of their data range with Aspose.Cells in C# | C# code to calculate average of each sparkline source data in an Excel file using Aspose.Cells | retrieve sparkline DataRange and compute numeric average with Aspose.Cells .NET library | collect list of sparkline averages from multiple worksheets using Aspose.Cells API | Aspose.Cells example for handling empty or non‑numeric sparkline data in C#
// Tags: Aspose.Cells sparkline average calculation | iterate sparkline groups Aspose.Cells C# | extract sparkline data range Aspose.Cells | handle non‑numeric sparkline data Aspose.Cells | collect sparkline statistics Excel Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using AsposeRange = Aspose.Cells.Range;

namespace SparklineAverageCollector
{
    // The sample loads an Excel workbook with Aspose.Cells, walks through every worksheet and each SparklineGroup, reads each sparkline's DataRange, creates the corresponding cell range, computes the numeric average (or records NaN for missing/non‑numeric data), stores the results in a List<double>, and outputs the collected averages.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that contains sparklines.
            // Change this path to point to a real file before running the program.
            string workbookPath = "input.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // List that will hold the average value of each sparkline.
                List<double> sparklineAverages = new List<double>();

                // Iterate through all worksheets in the workbook.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Access the collection of sparkline groups on the current worksheet.
                    SparklineGroupCollection groups = sheet.SparklineGroups;

                    // Iterate through each sparkline group.
                    for (int g = 0; g < groups.Count; g++)
                    {
                        SparklineGroup group = groups[g];
                        var sparklines = group.Sparklines;

                        for (int s = 0; s < sparklines.Count; s++)
                        {
                            Sparkline spark = sparklines[s];

                            try
                            {
                                // The DataRange property holds the address of the source data (e.g., "Sheet1!A1:D1").
                                string dataRange = spark.DataRange;

                                if (string.IsNullOrEmpty(dataRange))
                                {
                                    Console.WriteLine($"Warning: Sparkline at row {spark.Row}, column {spark.Column} has an empty DataRange.");
                                    sparklineAverages.Add(double.NaN);
                                    continue;
                                }

                                // Create a range object from the worksheet that contains the source data.
                                // CreateRange works with standard A1 notation; it also accepts a sheet name prefix.
                                AsposeRange range = sheet.Cells.CreateRange(dataRange);

                                if (range == null)
                                {
                                    Console.WriteLine($"Warning: Unable to resolve range \"{dataRange}\" for sparkline at row {spark.Row}, column {spark.Column}.");
                                    sparklineAverages.Add(double.NaN);
                                    continue;
                                }

                                // Compute the average of numeric values in the range.
                                double sum = 0.0;
                                int count = 0;

                                foreach (Cell cell in range)
                                {
                                    if (cell.Value != null && double.TryParse(cell.Value.ToString(), out double numeric))
                                    {
                                        sum += numeric;
                                        count++;
                                    }
                                }

                                if (count == 0)
                                {
                                    Console.WriteLine($"Info: No numeric data found in range \"{dataRange}\" for sparkline at row {spark.Row}, column {spark.Column}.");
                                    sparklineAverages.Add(double.NaN);
                                }
                                else
                                {
                                    double average = sum / count;
                                    sparklineAverages.Add(average);
                                    Console.WriteLine($"Sparkline (Row {spark.Row}, Column {spark.Column}) – Range \"{dataRange}\" – Average = {average}");
                                }
                            }
                            catch (Exception ex)
                            {
                                Console.WriteLine($"Error processing sparkline at row {spark.Row}, column {spark.Column}: {ex.Message}");
                                sparklineAverages.Add(double.NaN);
                            }
                        }
                    }
                }

                // Output the collected averages.
                Console.WriteLine("\n=== Collected Sparkline Averages ===");
                for (int i = 0; i < sparklineAverages.Count; i++)
                {
                    double avg = sparklineAverages[i];
                    string display = double.IsNaN(avg) ? "N/A (no numeric data)" : avg.ToString();
                    Console.WriteLine($"Sparkline #{i + 1}: {display}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
