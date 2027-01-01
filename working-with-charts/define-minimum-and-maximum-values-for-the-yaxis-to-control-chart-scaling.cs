// Title: Set explicit minimum and maximum values for a column chart’s Y‑axis with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set Y axis minimum value for column chart | how to fix Y‑axis range in Aspose.Cells chart programmatically | disable automatic Y‑axis scaling in Aspose.Cells .NET chart | custom major unit for value axis using Aspose.Cells C# | control Y‑axis limits of Excel chart with Aspose.Cells API
// Tags: value axis min max Aspose.Cells C# | turn off automatic axis scaling Aspose.Cells | column chart axis configuration Aspose.Cells | set major unit value axis Aspose.Cells | custom Y axis scaling .NET Excel chart

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a workbook, adds sample data, inserts a column chart, accesses the chart's value (Y) axis, disables automatic scaling, sets the minimum to 0 and maximum to 400, defines a major unit of 50, and saves the file as ChartWithCustomYAxis.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["B2"].PutValue(50);
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["B3"].PutValue(120);
            sheet.Cells["A4"].PutValue("C");
            sheet.Cells["B4"].PutValue(200);
            sheet.Cells["A5"].PutValue("D");
            sheet.Cells["B5"].PutValue(300);

            // Add a column chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart
            chart.NSeries.Add("B2:B5", true);          // Values
            chart.NSeries.CategoryData = "A2:A5";      // Categories

            // Access the value (Y) axis of the chart
            Axis valueAxis = chart.ValueAxis;

            // Turn off automatic scaling for min and max values
            valueAxis.IsAutomaticMinValue = false;
            valueAxis.IsAutomaticMaxValue = false;

            // Define the desired minimum and maximum values for the Y‑axis
            valueAxis.MinValue = 0;      // Minimum value displayed on the axis
            valueAxis.MaxValue = 400;    // Maximum value displayed on the axis

            // (Optional) Define a custom major unit to control tick spacing
            valueAxis.IsAutomaticMajorUnit = false;
            valueAxis.MajorUnit = 50;

            // Save the workbook to a file
            string outputPath = "ChartWithCustomYAxis.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
