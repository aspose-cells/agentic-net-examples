// Title: How to format the third series data labels as percentages in an Aspose.Cells column chart (C#)
// Common Searches: C# Aspose.Cells set percentage format for a specific chart series data labels | Apply custom number format to data labels of a column chart series using Aspose.Cells | Show percentage values on the third series data labels in an Aspose.Cells chart | Disable source cell number format linking for chart data labels in Aspose.Cells .NET | Aspose.Cells column chart data label formatting example in C#
// Tags: Aspose.Cells chart series data label custom format | C# column chart third series label percentage | disable source cell format for chart data labels Aspose.Cells | apply number format to chart data labels C# | Aspose.Cells data label formatting example

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a workbook, adds three data series (the third containing fractional values), inserts a column chart, and configures the third series' data labels to display values using a "0%" number format while unlinking them from the source cell format, then saves the file as an XLSX workbook.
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
            // Populate sample data with three series
            // -------------------------------------------------
            // Category labels
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["A2"].PutValue("A");
            worksheet.Cells["A3"].PutValue("B");
            worksheet.Cells["A4"].PutValue("C");

            // Series 1 values (numeric)
            worksheet.Cells["B1"].PutValue("Series1");
            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["B3"].PutValue(20);
            worksheet.Cells["B4"].PutValue(30);

            // Series 2 values (numeric)
            worksheet.Cells["C1"].PutValue("Series2");
            worksheet.Cells["C2"].PutValue(15);
            worksheet.Cells["C3"].PutValue(25);
            worksheet.Cells["C4"].PutValue(35);

            // Series 3 values (raw fractions that represent percentages)
            worksheet.Cells["D1"].PutValue("Series3");
            worksheet.Cells["D2"].PutValue(0.1); // 10%
            worksheet.Cells["D3"].PutValue(0.2); // 20%
            worksheet.Cells["D4"].PutValue(0.3); // 30%

            // -------------------------------------------------
            // Add a column chart covering the data range
            // -------------------------------------------------
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 6, 0, 20, 12);
            Chart chart = worksheet.Charts[chartIndex];

            // Add three series to the chart
            chart.NSeries.Add("B2:B4", true); // Series 1
            chart.NSeries.Add("C2:C4", true); // Series 2
            chart.NSeries.Add("D2:D4", true); // Series 3

            // Set the category (X‑axis) data
            chart.NSeries.CategoryData = "A2:A4";

            // -------------------------------------------------
            // Configure data labels for the third series
            // -------------------------------------------------
            Series thirdSeries = chart.NSeries[2]; // zero‑based index
            thirdSeries.DataLabels.ShowValue = true;          // display the value
            thirdSeries.DataLabels.NumberFormat = "0%";       // apply percentage format
            thirdSeries.DataLabels.NumberFormatLinked = false; // do not link to source cell format

            // -------------------------------------------------
            // Save the workbook
            // -------------------------------------------------
            string outputPath = "PercentageDataLabelsDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
