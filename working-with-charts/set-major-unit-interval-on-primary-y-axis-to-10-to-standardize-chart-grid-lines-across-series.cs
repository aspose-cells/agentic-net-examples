// Title: How to set a fixed major unit of 10 on the primary Y‑axis of a column chart using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set primary Y axis major unit to 10 for column chart | disable automatic major unit and define custom interval on chart value axis in Aspose.Cells | C# Aspose.Cells chart Y‑axis grid lines interval customization example | set fixed major unit for value axis in Aspose.Cells column chart programmatically | Aspose.Cells chart axis scaling fixed interval 10 C#
// Tags: primary y‑axis custom major unit Aspose.Cells C# | chart value axis fixed interval Aspose.Cells | column chart axis scaling Aspose.Cells | Aspose.Cells set major unit value axis programmatically | export chart with fixed y‑axis interval xlsx

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SetPrimaryYAxisMajorUnit
{
    // The example creates a workbook, fills it with sample data, adds a column chart, disables automatic major‑unit calculation on the primary Y‑axis, sets the MajorUnit to 10, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                // Column A – Category labels
                // Column B – Series 1 values
                // Column C – Series 2 values
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Series 1");
                sheet.Cells["C1"].PutValue("Series 2");

                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");

                sheet.Cells["B2"].PutValue(12);
                sheet.Cells["B3"].PutValue(25);
                sheet.Cells["B4"].PutValue(37);
                sheet.Cells["B5"].PutValue(45);

                sheet.Cells["C2"].PutValue(18);
                sheet.Cells["C3"].PutValue(30);
                sheet.Cells["C4"].PutValue(42);
                sheet.Cells["C5"].PutValue(55);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart (series data: B2:C5, categories: A2:A5)
                chart.NSeries.Add("B2:C5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Optional chart title
                chart.Title.Text = "Sample Column Chart";
                chart.Title.IsVisible = true;

                // Configure the primary Y‑axis (value axis) with a fixed major unit of 10
                Axis primaryYAxis = chart.ValueAxis;
                primaryYAxis.IsAutomaticMajorUnit = false; // Disable automatic calculation
                primaryYAxis.MajorUnit = 10;                // Set the interval to 10

                // Save the workbook
                string outputPath = "ChartWithFixedYAxisMajorUnit.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Primary Y‑axis major unit is set to 10.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
