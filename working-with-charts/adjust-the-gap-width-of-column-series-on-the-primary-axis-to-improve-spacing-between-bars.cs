// Title: Increase column chart bar spacing by setting series GapWidth in Aspose.Cells for C#
// Common Searches: how to increase bar spacing in a column chart using Aspose.Cells C# | Aspose.Cells set series GapWidth property for column charts | adjust column chart series overlap and gap width in .NET | increase column chart gap width percentage with Aspose.Cells | C# code to change column chart bar spacing in Excel workbook
// Tags: column chart series gap width Aspose.Cells | set series GapWidth C# | column chart bar spacing adjustment .NET | chart series Overlap property Aspose.Cells | modify column chart spacing Excel

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a workbook, adds sample data, inserts a column chart, and iterates through each series to set GapWidth to 250 and Overlap to 0, resulting in wider spacing between bars, then saves the file as AdjustedGapWidthChart.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["B1"].PutValue("Series1");
            worksheet.Cells["C1"].PutValue("Series2");

            worksheet.Cells["A2"].PutValue("A");
            worksheet.Cells["A3"].PutValue("B");
            worksheet.Cells["A4"].PutValue("C");

            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["B3"].PutValue(20);
            worksheet.Cells["B4"].PutValue(30);

            worksheet.Cells["C2"].PutValue(15);
            worksheet.Cells["C3"].PutValue(25);
            worksheet.Cells["C4"].PutValue(35);

            // Add a column chart to the worksheet
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = worksheet.Charts[chartIndex];

            // Set the data range for the chart
            chart.NSeries.Add("B2:C4", true);          // Values for both series
            chart.NSeries.CategoryData = "A2:A4";      // Categories

            // Adjust the gap width for each series on the primary axis
            // GapWidth is expressed as a percentage (default 150). Larger values increase spacing.
            foreach (Series series in chart.NSeries)
            {
                series.GapWidth = 250;   // Increase the gap between bars
                series.Overlap = 0;      // Ensure bars do not overlap
            }

            // Save the workbook
            string outputPath = "AdjustedGapWidthChart.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
