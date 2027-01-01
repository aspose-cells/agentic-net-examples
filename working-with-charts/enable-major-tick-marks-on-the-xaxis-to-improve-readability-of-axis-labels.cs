// Title: Enable major tick marks on the X‑axis of a column chart using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to show major tick marks on chart X axis | set outside major tick marks for category axis in Aspose.Cells column chart | Aspose.Cells chart axis tick label spacing C# example | display major tick marks on Excel column chart with Aspose.Cells .NET | configure category axis tick marks using Aspose.Cells API in C#
// Tags: Aspose.Cells X axis major tick marks | category axis tick mark customization Aspose.Cells | C# column chart axis formatting Aspose.Cells | Excel chart tick label spacing Aspose.Cells | Aspose.Cells chart tick mark settings .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a workbook, adds month and sales data, inserts a column chart, and configures the category (X) axis to display outside major tick marks with explicit label spacing, then saves the result as ChartWithMajorTickMarks.xlsx.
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
            worksheet.Cells["A1"].PutValue("Month");
            worksheet.Cells["B1"].PutValue("Sales");

            string[] months = { "Jan", "Feb", "Mar", "Apr", "May", "Jun" };
            double[] sales = { 1200, 1500, 1800, 1300, 1700, 1600 };

            for (int i = 0; i < months.Length; i++)
            {
                worksheet.Cells[i + 1, 0].PutValue(months[i]);   // Column A
                worksheet.Cells[i + 1, 1].PutValue(sales[i]);   // Column B
            }

            // Add a column chart to the worksheet
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = worksheet.Charts[chartIndex];

            // Set the data source for the series and the category (X) axis
            chart.NSeries.Add("B2:B7", true);
            chart.NSeries.CategoryData = "A2:A7";

            // Enable major tick marks on the X‑axis (CategoryAxis)
            Axis categoryAxis = chart.CategoryAxis;
            categoryAxis.MajorTickMark = TickMarkType.Outside;   // Show major tick marks outside the axis
            categoryAxis.MinorTickMark = TickMarkType.None;      // Optional: hide minor tick marks
            categoryAxis.TickLabelSpacing = 1;                  // Ensure each label gets a tick
            categoryAxis.IsAutoTickLabelSpacing = false;        // Use the explicit spacing set above

            // Recalculate the chart to apply the changes
            chart.Calculate();

            // Save the workbook
            string outputPath = "ChartWithMajorTickMarks.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
