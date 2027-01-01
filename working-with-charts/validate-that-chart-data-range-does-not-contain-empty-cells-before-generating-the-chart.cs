// Title: C# – Validate chart data range for empty cells before creating a column chart with Aspose.Cells
// Common Searches: Aspose.Cells C# check for blank cells in a chart data range before adding the chart | How to abort chart creation in Aspose.Cells when the source range contains empty values | Validate worksheet range for null values prior to generating a column chart using Aspose.Cells .NET | C# Aspose.Cells example to detect empty cells in a series range and skip chart generation | Prevent Aspose.Cells column chart from using rows with missing data in C#
// Tags: chart data range validation Aspose.Cells | detect empty cells in worksheet range C# | abort chart creation on blank values Aspose.Cells | column chart generation after range check Aspose.Cells | Aspose.Cells range iteration for null values

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartDataValidationExample
{
    // The example loads an existing workbook or creates a new one with sample data that includes an intentional empty cell, then iterates over the specified values range (B2:B5) to detect any null cell values. If a blank cell is found, chart creation is aborted; otherwise a column chart is added, its series and category data are set, and the workbook is saved as output.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook;

            // Load existing workbook if present; otherwise create a new one with sample data
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                workbook = new Workbook();
                Worksheet wsCreate = workbook.Worksheets[0];

                // Populate sample data (including a deliberate empty cell for demonstration)
                wsCreate.Cells["A1"].PutValue("Category");
                wsCreate.Cells["B1"].PutValue("Value");
                wsCreate.Cells["A2"].PutValue("Item1");
                wsCreate.Cells["B2"].PutValue(10);
                wsCreate.Cells["A3"].PutValue("Item2");
                wsCreate.Cells["B3"].PutValue(20);
                wsCreate.Cells["A4"].PutValue("Item3");
                // B4 left empty intentionally
                wsCreate.Cells["A5"].PutValue("Item4");
                wsCreate.Cells["B5"].PutValue(40);

                Console.WriteLine("Created new workbook with sample data.");
            }

            // Work with the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the data range for the chart (values) and category range
            string valuesRange = "B2:B5";          // Values for series
            string categoryRange = "A2:A5";        // Categories

            // Validate that the values range does not contain empty cells
            bool rangeHasEmptyCells = false;
            try
            {
                // Create a range object from the address string
                Aspose.Cells.Range range = worksheet.Cells.CreateRange(valuesRange);

                // Iterate through each cell in the range
                foreach (Cell cell in range)
                {
                    // A cell is considered empty if its value is null
                    if (cell.Value == null)
                    {
                        rangeHasEmptyCells = true;
                        Console.WriteLine($"Empty cell found at {cell.Name}.");
                        break;
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while validating range \"{valuesRange}\": {ex.Message}");
                return;
            }

            if (rangeHasEmptyCells)
            {
                Console.WriteLine("Chart creation aborted because the data range contains empty cells.");
            }
            else
            {
                try
                {
                    // Add a chart to the worksheet
                    int chartIndex = worksheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                    Chart chart = worksheet.Charts[chartIndex];

                    // Set the data source for the chart
                    chart.NSeries.Add(valuesRange, true);
                    chart.NSeries.CategoryData = categoryRange;

                    // Optional: customize the first series (e.g., set name)
                    if (chart.NSeries.Count > 0)
                    {
                        Series firstSeries = chart.NSeries[0];
                        firstSeries.Name = "Sample Series";
                    }

                    Console.WriteLine("Chart created successfully.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create chart: {ex.Message}");
                }
            }

            // Save the workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
