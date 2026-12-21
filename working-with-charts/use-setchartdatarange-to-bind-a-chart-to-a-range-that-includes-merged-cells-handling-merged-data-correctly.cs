// Title: Create a column chart bound to a merged‑cell range using SetChartDataRange in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# bind chart to range that includes merged cells | SetChartDataRange with merged cells example in .NET | How to plot a column chart from merged quarter labels using Aspose.Cells | C# chart data range including merged cells Aspose.Cells tutorial | Create Excel column chart from merged cell range with Aspose.Cells API
// Tags: SetChartDataRange merged cells | Aspose.Cells column chart from merged range | binding chart to merged cell range .NET | Excel chart data binding merged cells Aspose | create column chart with merged quarter labels

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using AsposeRange = Aspose.Cells.Range;

// The example demonstrates how to merge cells for a quarter label, populate sales data, add a column chart, and correctly bind the chart to the range A1:B7 (which contains merged cells) using SetChartDataRange with vertical orientation, then save the workbook as MergedChartDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // -------------------------------------------------
            // Populate data where the first quarter is merged
            // -------------------------------------------------
            // Header row
            worksheet.Cells["A1"].PutValue("Quarter");
            worksheet.Cells["B1"].PutValue("Sales");

            // Merge cells A2:A4 to represent Q1 as a single label
            AsposeRange q1Range = worksheet.Cells.CreateRange("A2", "A4");
            q1Range.Merge();
            worksheet.Cells["A2"].PutValue("Q1");

            // Sales values for each month in Q1
            worksheet.Cells["B2"].PutValue(1200);
            worksheet.Cells["B3"].PutValue(1500);
            worksheet.Cells["B4"].PutValue(1300);

            // Remaining quarters without merging
            worksheet.Cells["A5"].PutValue("Q2");
            worksheet.Cells["B5"].PutValue(1600);

            worksheet.Cells["A6"].PutValue("Q3");
            worksheet.Cells["B6"].PutValue(1700);

            worksheet.Cells["A7"].PutValue("Q4");
            worksheet.Cells["B7"].PutValue(1800);

            // -------------------------------------------------
            // Add a column chart and bind it to the range that
            // includes the merged cells (A1:B7)
            // -------------------------------------------------
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 9, 0, 25, 7);
            Chart chart = worksheet.Charts[chartIndex];

            // Bind chart data. The range includes the merged cells.
            // isVertical = true means series are plotted by column.
            chart.SetChartDataRange("A1:B7", true);

            // Optional: give the chart a title
            chart.Title.Text = "Quarterly Sales";

            // -------------------------------------------------
            // Save the workbook
            // -------------------------------------------------
            string outputPath = "MergedChartDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
