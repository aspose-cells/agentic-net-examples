// Title: Create a column chart and set its data source with SetChartDataRange using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# example for creating a column chart and defining the data range | how to use SetChartDataRange to bind worksheet data to a column chart in Aspose.Cells | programmatically add a column chart with vertical series orientation in Aspose.Cells .NET | C# code to set chart data source range A1:C4 for a column chart using Aspose.Cells | saving a workbook with a column chart to XLSX after setting data range in Aspose.Cells
// Tags: column chart SetChartDataRange Aspose.Cells | assign worksheet data range to chart C# Aspose.Cells | vertical series orientation column chart Aspose.Cells | create column chart from cells A1:C4 Aspose.Cells | save workbook with chart as XLSX Aspose.Cells | add chart to worksheet programmatically Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a new workbook, populates cells A1:C4 with category and series data, adds a column chart to the worksheet, binds the chart to the data range using SetChartDataRange("A1:C4", true) for vertical series orientation, sets a chart title, and saves the file as ColumnChart_SetChartDataRange.xlsx.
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

            worksheet.Cells["A2"].PutValue("Jan");
            worksheet.Cells["A3"].PutValue("Feb");
            worksheet.Cells["A4"].PutValue("Mar");

            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["B3"].PutValue(20);
            worksheet.Cells["B4"].PutValue(30);

            worksheet.Cells["C2"].PutValue(15);
            worksheet.Cells["C3"].PutValue(25);
            worksheet.Cells["C4"].PutValue(35);

            // Add a column chart to the worksheet
            // Parameters: chart type, top row, left column, bottom row, right column
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = worksheet.Charts[chartIndex];

            // Assign the data source for the chart using SetChartDataRange
            // The range includes categories (A1:A4) and two series (B1:C4)
            // isVertical = true means each column represents a series
            chart.SetChartDataRange("A1:C4", true);

            // Optional: set a chart title
            chart.Title.Text = "Monthly Sales";

            // Save the workbook to a file
            string outputPath = "ColumnChart_SetChartDataRange.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
