// Title: How to add a secondary value axis and bind a chart series to it in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create column chart with secondary Y axis for revenue series | Set PlotOnSecondAxis property for a series in Aspose.Cells .NET | Customize secondary axis title and range in an Aspose.Cells chart | Verify secondary value axis existence in an Aspose.Cells workbook | Save workbook with dual‑axis chart using Aspose.Cells C#
// Tags: secondary Y axis Aspose.Cells C# | dual axis column chart Aspose.Cells | PlotOnSecondAxis property Aspose.Cells | custom secondary axis range Aspose.Cells | bind chart series to secondary axis .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SecondaryYAxisDemo
{
    // The example creates a workbook, adds month, units sold, and revenue data, builds a column chart, adds two series, assigns the revenue series to a secondary Y axis using PlotOnSecondAxis, customizes the secondary axis title, minimum and maximum values, and major unit, formats axis fonts, optionally adjusts the primary axis, checks that the secondary axis exists, and saves the file as SecondaryYAxisDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data
                // Category column
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");

                // Primary series (e.g., Units Sold)
                sheet.Cells["B1"].PutValue("Units Sold");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(170);
                sheet.Cells["B5"].PutValue(200);

                // Secondary series (e.g., Revenue)
                sheet.Cells["C1"].PutValue("Revenue");
                sheet.Cells["C2"].PutValue(30000);
                sheet.Cells["C3"].PutValue(45000);
                sheet.Cells["C4"].PutValue(50000);
                sheet.Cells["C5"].PutValue(62000);

                // 3. Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Add the two series to the chart
                // First series uses the primary Y‑axis
                chart.NSeries.Add("B2:B5", true);
                // Second series will be plotted on the secondary Y‑axis
                chart.NSeries.Add("C2:C5", true);

                // Set the category (X) axis data
                chart.NSeries.CategoryData = "A2:A5";

                // 5. Link the second series to the secondary Y‑axis
                // Series collection is zero‑based; index 1 is the second series
                chart.NSeries[1].PlotOnSecondAxis = true;

                // 6. Customize the secondary Y‑axis (Value axis)
                Axis secondaryValueAxis = chart.SecondValueAxis;
                secondaryValueAxis.Title.Text = "Revenue (USD)";
                secondaryValueAxis.IsAutomaticMinValue = false;
                secondaryValueAxis.MinValue = 0;
                secondaryValueAxis.IsAutomaticMaxValue = false;
                secondaryValueAxis.MaxValue = 70000;
                secondaryValueAxis.MajorUnit = 10000;
                secondaryValueAxis.Title.Font.IsBold = true;
                secondaryValueAxis.Title.Font.Size = 12;

                // Optional: customize the primary Y‑axis for clarity
                Axis primaryValueAxis = chart.ValueAxis;
                primaryValueAxis.Title.Text = "Units Sold";
                primaryValueAxis.Title.Font.IsBold = true;
                primaryValueAxis.Title.Font.Size = 12;

                // 7. Verify that the secondary value axis exists
                bool hasSecondaryValueAxis = chart.HasAxis(AxisType.Value, false);
                Console.WriteLine("Secondary Value Axis exists: " + hasSecondaryValueAxis);

                // 8. Save the workbook
                string outFile = "SecondaryYAxisDemo.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved to " + outFile);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
