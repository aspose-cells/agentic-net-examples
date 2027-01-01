// Title: Hide a specific series in a stacked bar chart with Aspose.Cells for C# by removing it from the NSeries collection
// Common Searches: C# Aspose.Cells hide second series in stacked bar chart | How to remove a series from an Aspose.Cells chart without deleting data | Aspose.Cells NSeries.RemoveAt example for stacked bar chart | Programmatically hide a series in an XLSX chart using Aspose.Cells | Aspose.Cells chart series visibility control in .NET
// Tags: Aspose.Cells NSeries.RemoveAt usage | remove series from stacked bar chart Aspose.Cells | hide chart series C# Aspose.Cells | stacked bar chart series visibility .NET | Aspose.Cells chart series removal XLSX

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a workbook, populates data, adds a stacked bar chart, and hides the second series by calling chart.NSeries.RemoveAt(1). Remaining series are renamed and the workbook is saved as an XLSX file.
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
            // Populate sample data for a stacked bar chart
            // -------------------------------------------------
            // Header row
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["B1"].PutValue("Series1");
            worksheet.Cells["C1"].PutValue("Series2");
            worksheet.Cells["D1"].PutValue("Series3");

            // Category labels
            worksheet.Cells["A2"].PutValue("Q1");
            worksheet.Cells["A3"].PutValue("Q2");
            worksheet.Cells["A4"].PutValue("Q3");

            // Series values
            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["B3"].PutValue(20);
            worksheet.Cells["B4"].PutValue(30);

            worksheet.Cells["C2"].PutValue(15);
            worksheet.Cells["C3"].PutValue(25);
            worksheet.Cells["C4"].PutValue(35);

            worksheet.Cells["D2"].PutValue(5);
            worksheet.Cells["D3"].PutValue(10);
            worksheet.Cells["D4"].PutValue(15);

            // -------------------------------------------------
            // Add a stacked bar chart (horizontal)
            // -------------------------------------------------
            // Parameters: chart type, upper‑left row, upper‑left column, lower‑right row, lower‑right column
            int chartIndex = worksheet.Charts.Add(ChartType.BarStacked, 5, 0, 20, 10);
            Chart chart = worksheet.Charts[chartIndex];

            // Add all three series at once. The first argument is the data range, the second indicates that the first column is not a category.
            chart.NSeries.Add("B2:D4", true);
            // Set the category (X‑axis) labels
            chart.NSeries.CategoryData = "A2:A4";

            // -------------------------------------------------
            // Hide a specific series (Series2) by removing it from the collection
            // -------------------------------------------------
            // Series collection is zero‑based; index 1 corresponds to the second series (Series2)
            // Removing the series effectively hides it from the chart.
            chart.NSeries.RemoveAt(1);

            // Optional: give each remaining series a name for clarity
            chart.NSeries[0].Name = "Series1";
            // After removal, the original Series3 becomes index 1
            chart.NSeries[1].Name = "Series3";

            // -------------------------------------------------
            // Save the workbook
            // -------------------------------------------------
            string outputPath = "HiddenSeriesStackedBarChart.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'. Series2 is hidden in the chart.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
