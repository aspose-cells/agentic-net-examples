using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace PivotChartAxisNumberFormatDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found at \"{inputPath}\".");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Locate the first chart (assumed to be a PivotChart)
                Chart pivotChart = null;
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    if (sheet.Charts.Count > 0)
                    {
                        pivotChart = sheet.Charts[0];
                        Console.WriteLine($"Found chart \"{pivotChart.Name}\" on worksheet \"{sheet.Name}\".");
                        break;
                    }
                }

                if (pivotChart == null)
                {
                    Console.WriteLine("No chart found in the workbook. Exiting.");
                    return;
                }

                // Custom number format for the axis labels (e.g., two decimals with a suffix)
                string customNumberFormat = "#,##0.00\" units\"";

                // Apply the custom format to the category (X) axis
                if (pivotChart.CategoryAxis != null && pivotChart.CategoryAxis.TickLabels != null)
                {
                    try
                    {
                        pivotChart.CategoryAxis.TickLabels.NumberFormat = customNumberFormat;
                        Console.WriteLine("Custom number format applied to Category (X) axis.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine("Failed to set format for Category axis: " + ex.Message);
                    }
                }

                // Apply the custom format to the value (Y) axis
                if (pivotChart.ValueAxis != null && pivotChart.ValueAxis.TickLabels != null)
                {
                    try
                    {
                        pivotChart.ValueAxis.TickLabels.NumberFormat = customNumberFormat;
                        Console.WriteLine("Custom number format applied to Value (Y) axis.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine("Failed to set format for Value axis: " + ex.Message);
                    }
                }

                // Ensure the output directory exists
                string outDirectory = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outDirectory) && !Directory.Exists(outDirectory))
                {
                    Directory.CreateDirectory(outDirectory);
                    Console.WriteLine($"Created output directory: {outDirectory}");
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