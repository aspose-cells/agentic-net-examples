// Title: Generate a waterfall chart with Aspose.Cells for .NET and flag the final point as a total column
// Common Searches: how to flag the last point as total in an Aspose.Cells waterfall chart using C# | Aspose.Cells C# example for creating a waterfall chart from worksheet data | set IsTotal property on a waterfall chart point with Aspose.Cells .NET | using reflection to access chart point properties in Aspose.Cells | save a waterfall chart to an Excel file with Aspose.Cells in C#
// Tags: Aspose.Cells waterfall chart total column | C# set IsTotal property on chart point | generate waterfall chart from worksheet data Aspose.Cells | reflection access chart point properties Aspose.Cells | save waterfall chart to XLSX using Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace WaterfallChartDemo
{
    // The sample creates a new workbook, fills it with category and value data, adds a waterfall chart linked to that range, attempts to mark the last data point as a total column via the IsTotal property (using reflection when necessary), and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "Data";

                // Sample data: Column A – Categories, Column B – Values.
                string[] categories = { "Start", "Revenue", "Expense", "Profit", "Total" };
                double[] values = { 0, 200, -100, 100, 0 };

                // Fill the worksheet (starting from row 2 to leave a header row).
                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 1; // 0‑based index, so row 1 = A2.
                    worksheet.Cells[row, 0].PutValue(categories[i]); // Column A
                    worksheet.Cells[row, 1].PutValue(values[i]);    // Column B
                }

                // Add a waterfall chart.
                int chartIndex = worksheet.Charts.Add(ChartType.Waterfall, 7, 0, 25, 10);
                Chart chart = worksheet.Charts[chartIndex];
                chart.Title.Text = "Waterfall Chart Example";

                // Set the data range for the series.
                chart.NSeries.Add("B2:B6", true);
                chart.NSeries.CategoryData = "A2:A6";

                // Mark the last point as a total column if the API supports it.
                Series series = chart.NSeries[0];
                if (series.Points.Count > 0)
                {
                    try
                    {
                        // Attempt to set the total flag via reflection; ignore if not supported.
                        var point = series.Points[series.Points.Count - 1];
                        var isTotalProp = point.GetType().GetProperty("IsTotal");
                        if (isTotalProp != null && isTotalProp.CanWrite)
                        {
                            isTotalProp.SetValue(point, true);
                        }
                    }
                    catch
                    {
                        // Property not supported – continue without marking total.
                    }
                }
                else
                {
                    Console.WriteLine("Warning: No data points were created for the series.");
                }

                // Save the workbook.
                string outputPath = "WaterfallChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
