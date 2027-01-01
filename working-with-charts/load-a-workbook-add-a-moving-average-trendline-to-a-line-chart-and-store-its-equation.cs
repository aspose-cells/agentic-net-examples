// Title: Create a line chart, add a moving‑average trendline, display its equation, and save the workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# how to add a moving average trendline to an Aspose.Cells line chart and show the equation | Aspose.Cells retrieve moving average trendline equation from chart programmatically | Add trendline to a line chart and export its equation with Aspose.Cells .NET | Generate line chart with moving average trendline and get equation using Aspose.Cells | Aspose.Cells calculate chart to display trendline label in C#
// Tags: add moving average trendline Aspose.Cells C# | display trendline equation line chart Aspose.Cells | chart.Calculate generate trendline label Aspose.Cells | extract trendline datalabel text Aspose.Cells | save workbook with updated chart Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsTrendlineExample
{
    // The example loads an existing workbook or creates a new one with sample data, ensures a line chart is present, adds a moving‑average trendline (period 3) to the first series, enables equation display, forces chart calculation to generate the label, reads the equation from the trendline's data label, and saves the workbook with the updated chart.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Try to load an existing workbook; if it does not exist, create a new one with sample data
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];

                    // Populate sample data for a line chart
                    ws.Cells["A1"].PutValue("Category");
                    ws.Cells["B1"].PutValue("Value");
                    ws.Cells["A2"].PutValue("Jan");
                    ws.Cells["A3"].PutValue("Feb");
                    ws.Cells["A4"].PutValue("Mar");
                    ws.Cells["A5"].PutValue("Apr");
                    ws.Cells["A6"].PutValue("May");
                    ws.Cells["B2"].PutValue(10);
                    ws.Cells["B3"].PutValue(20);
                    ws.Cells["B4"].PutValue(15);
                    ws.Cells["B5"].PutValue(25);
                    ws.Cells["B6"].PutValue(30);
                }

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure there is at least one line chart; create one if necessary
                Chart chart = null;
                if (worksheet.Charts.Count > 0)
                {
                    // Use the first chart that is a line chart; otherwise create a new one
                    foreach (Chart c in worksheet.Charts)
                    {
                        if (c.Type == ChartType.Line || c.Type == ChartType.LineWithDataMarkers ||
                            c.Type == ChartType.LineStacked || c.Type == ChartType.Line100PercentStacked)
                        {
                            chart = c;
                            break;
                        }
                    }
                }

                if (chart == null)
                {
                    // Add a new line chart
                    int chartIndex = worksheet.Charts.Add(ChartType.Line, 5, 0, 20, 10);
                    chart = worksheet.Charts[chartIndex];
                    Console.WriteLine("Created a new line chart.");
                }

                // Define the data range for the chart if it has no series yet
                if (chart.NSeries.Count == 0)
                {
                    // Assume data is in columns A (categories) and B (values) starting from row 2
                    chart.NSeries.Add("B2:B6", true);
                    chart.NSeries.CategoryData = "A2:A6";
                    Console.WriteLine("Added data series to the chart.");
                }

                // Add a Moving Average trendline to the first series
                Series series = chart.NSeries[0];
                int trendlineIndex = series.TrendLines.Add(TrendlineType.MovingAverage);
                Trendline movingAvgTrendline = series.TrendLines[trendlineIndex];

                // Configure the moving average (period can be any positive integer; using 3 as example)
                movingAvgTrendline.Period = 3;

                // Display the equation on the chart
                movingAvgTrendline.DisplayEquation = true;

                // Optionally, you can also display the R‑squared value
                movingAvgTrendline.DisplayRSquared = false;

                // Force chart calculation so that the trendline label (equation) is generated
                chart.Calculate();

                // Retrieve the equation text from the trendline's data label
                string equation = movingAvgTrendline.DataLabels.Text;
                Console.WriteLine($"Moving Average Trendline Equation: {equation}");

                // Save the workbook with the updated chart
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
