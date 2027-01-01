using System;
using Aspose.Cells;
using Aspose.Cells.Charts; // Required for Chart, ChartType, LegendPositionType

namespace TenSheetsWithCharts
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook. By default it contains one worksheet which we will remove.
                Workbook workbook = new Workbook();
                // Remove the default worksheet because we will add our own ten worksheets.
                workbook.Worksheets.Clear();

                // Loop to create 10 worksheets, each with its own data table and chart.
                for (int i = 0; i < 10; i++)
                {
                    // Add a new worksheet and give it a meaningful name.
                    Worksheet sheet = workbook.Worksheets.Add($"Sheet{i + 1}");
                    Cells cells = sheet.Cells;

                    // Populate a simple data table.
                    // Header row
                    cells[0, 0].PutValue("Category");
                    cells[0, 1].PutValue("Value");

                    // Fill 5 rows of sample data.
                    for (int row = 1; row <= 5; row++)
                    {
                        cells[row, 0].PutValue($"Item {row}");
                        // Use a deterministic value so the example is reproducible.
                        cells[row, 1].PutValue((i + 1) * row * 10);
                    }

                    // Define chart placement.
                    int chartUpperLeftRow = 7;
                    int chartUpperLeftColumn = 0;
                    int chartLowerRightRow = 20;
                    int chartLowerRightColumn = 7;

                    // Add the chart and obtain its object.
                    int chartIndex = sheet.Charts.Add(ChartType.Column,
                                                      chartUpperLeftRow, chartUpperLeftColumn,
                                                      chartLowerRightRow, chartLowerRightColumn);
                    Chart chart = sheet.Charts[chartIndex];

                    // Set the data series for the chart.
                    // The series values are in B2:B6 (rows 1‑5, column 1) and categories are in A2:A6.
                    chart.NSeries.Add("B2:B6", true);
                    chart.NSeries.CategoryData = "A2:A6";

                    // Optional: give the chart a title.
                    chart.Title.Text = $"Sample Chart for Sheet {i + 1}";

                    // Optional: set the legend position.
                    chart.Legend.Position = LegendPositionType.Bottom;

                    // No explicit Refresh method is required; the chart reflects the data automatically.
                }

                // Save the workbook to a file.
                string outputPath = "TenSheetsWithCharts.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}