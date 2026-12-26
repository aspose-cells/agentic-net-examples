using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsStackedAreaIsTotalDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate sample data for a stacked area chart
                // Categories in column A, three series in columns B, C, D
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Series 1");
                sheet.Cells["C1"].PutValue("Series 2");
                sheet.Cells["D1"].PutValue("Series 3");

                string[] categories = { "Jan", "Feb", "Mar", "Apr", "May" };
                double[,] values = {
                    { 10, 20, 30 },
                    { 15, 25, 35 },
                    { 20, 30, 40 },
                    { 25, 35, 45 },
                    { 30, 40, 50 }
                };

                for (int i = 0; i < categories.Length; i++)
                {
                    sheet.Cells[i + 1, 0].PutValue(categories[i]);          // Column A
                    sheet.Cells[i + 1, 1].PutValue(values[i, 0]);          // Series 1
                    sheet.Cells[i + 1, 2].PutValue(values[i, 1]);          // Series 2
                    sheet.Cells[i + 1, 3].PutValue(values[i, 2]);          // Series 3
                }

                // Add an area chart (use Area if StackedArea is unavailable in the current version)
                int chartIndex = sheet.Charts.Add(ChartType.Area, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Stacked Area Chart with Total";

                // Add all three series to the chart (true = use categories from column A)
                chart.NSeries.Add("B2:D6", true);

                // Attempt to set the IsTotal flag on the last data point of the top series.
                // This is done via reflection to stay compatible with versions where
                // DataPoint or its IsTotal property may not be directly accessible.
                if (chart.NSeries.Count > 0)
                {
                    Series topSeries = chart.NSeries[chart.NSeries.Count - 1];
                    var dataPointsProp = topSeries.GetType().GetProperty("DataPoints");
                    if (dataPointsProp != null)
                    {
                        var dataPoints = dataPointsProp.GetValue(topSeries, null);
                        var countProp = dataPoints?.GetType().GetProperty("Count");
                        int pointCount = countProp != null ? (int)countProp.GetValue(dataPoints, null) : 0;

                        if (pointCount > 0)
                        {
                            // Retrieve the last DataPoint (index is zero‑based)
                            var getItemMethod = dataPoints.GetType().GetMethod("get_Item");
                            var lastPoint = getItemMethod?.Invoke(dataPoints, new object[] { pointCount - 1 });

                            // Set IsTotal = true if the property exists
                            var isTotalProp = lastPoint?.GetType().GetProperty("IsTotal");
                            if (isTotalProp != null && isTotalProp.CanWrite)
                            {
                                isTotalProp.SetValue(lastPoint, true);
                                Console.WriteLine("IsTotal flag set on the last data point of the top series.");
                            }
                            else
                            {
                                Console.WriteLine("IsTotal property not available in this Aspose.Cells version.");
                            }
                        }
                        else
                        {
                            Console.WriteLine("The top series contains no data points.");
                        }
                    }
                    else
                    {
                        Console.WriteLine("DataPoints collection not available in this Aspose.Cells version.");
                    }
                }
                else
                {
                    Console.WriteLine("No series were added to the chart.");
                }

                // Save the workbook
                string outputPath = "StackedAreaIsTotal.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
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