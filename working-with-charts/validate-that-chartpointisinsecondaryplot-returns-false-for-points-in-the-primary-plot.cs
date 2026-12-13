// Title: Checking that ChartPoint.IsInSecondaryPlot returns false for primary plot points in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# how to determine if a chart point belongs to the secondary plot | verify ChartPoint.IsInSecondaryPlot is false for primary series in a pie chart using Aspose.Cells | C# code sample to validate chart point secondary plot status with Aspose.Cells | detect primary plot points in Aspose.Cells chart and ensure IsInSecondaryPlot is false | Aspose.Cells chart point property IsInSecondaryPlot usage example in .NET
// Tags: chartpoint secondary plot detection aspnet | aspnet cells chart series primary plot verification | aspnet cells pie chart point property check | aspnet cells chart point IsInSecondaryPlot usage | aspnet cells workbook chart validation

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartPointSecondaryPlotValidation
{
    // The example creates a workbook with a pie chart, iterates through the first series' ChartPoint collection, and confirms that each point reports IsInSecondaryPlot = false, indicating they belong to the primary plot. Results are logged and the workbook is saved for manual review.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data for a pie chart (A1:B3)
            worksheet.Cells["A1"].PutValue(50);
            worksheet.Cells["A2"].PutValue(100);
            worksheet.Cells["A3"].PutValue(150);
            worksheet.Cells["B1"].PutValue(60);
            worksheet.Cells["B2"].PutValue(32);
            worksheet.Cells["B3"].PutValue(50);

            // Add a pie chart (supports secondary plots)
            int chartIndex = worksheet.Charts.Add(ChartType.Pie, 5, 0, 25, 10);
            Chart chart = worksheet.Charts[chartIndex];

            // Set the data source for the chart
            chart.NSeries.Add("A1:B3", true);

            // Retrieve the collection of points in the first series
            ChartPointCollection points = chart.NSeries[0].Points;

            // Validate that each point is in the primary plot (IsInSecondaryPlot == false)
            for (int i = 0; i < points.Count; i++)
            {
                ChartPoint point = points[i];
                bool isInSecondary = point.IsInSecondaryPlot;

                if (isInSecondary)
                {
                    // Failure: a point that should be primary is marked as secondary
                    Console.WriteLine($"Validation FAILED: Point at index {i} reports IsInSecondaryPlot = true.");
                    // Exit with non‑zero code to indicate error
                    Environment.Exit(1);
                }
                else
                {
                    Console.WriteLine($"Point {i}: IsInSecondaryPlot = false (as expected).");
                }
            }

            Console.WriteLine("All points correctly report IsInSecondaryPlot = false.");

            // Optionally, demonstrate that setting the property works (not required for validation)
            // points[0].IsInSecondaryPlot = true; // Uncomment to test a secondary plot point

            // Save the workbook (useful for manual inspection)
            string outputPath = "ChartPointPrimaryPlotValidation.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
    }
}
