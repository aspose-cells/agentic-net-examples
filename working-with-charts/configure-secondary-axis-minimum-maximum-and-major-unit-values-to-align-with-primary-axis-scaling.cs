// Title: Set matching minimum, maximum, and major unit values for a secondary value axis in an Aspose.Cells column chart (C#)
// Common Searches: Aspose.Cells C# set secondary axis minimum value | copy primary axis scaling to secondary axis in Aspose.Cells chart | C# example of custom range for secondary value axis in Aspose.Cells | align secondary axis max and major unit with primary axis Aspose.Cells | programmatically configure secondary axis scaling Aspose.Cells C#
// Tags: secondary axis min max Aspose.Cells | chart secondary axis scale settings C# | Aspose.Cells column chart secondary value axis | custom axis range configuration Aspose.Cells | synchronize primary and secondary axes Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ConfigureSecondaryAxisScaling
{
    // The sample creates a workbook, adds a column chart with primary (Sales) and secondary (Profit) series, sets explicit minimum, maximum, and major unit values on the primary value axis, then copies those settings to the secondary value axis so both axes are aligned, makes the secondary axis visible with a title, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data
                // Primary series (left axis)
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);

                // Secondary series (right axis)
                sheet.Cells["C1"].PutValue("Profit");
                sheet.Cells["C2"].PutValue(3000);
                sheet.Cells["C3"].PutValue(3500);
                sheet.Cells["C4"].PutValue(4000);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Add the primary series (Sales) and secondary series (Profit)
                chart.NSeries.Add("B2:B4", true);          // Primary series
                chart.NSeries.Add("C2:C4", true);          // Secondary series
                chart.NSeries.CategoryData = "A2:A4";

                // Plot the second series on the secondary (right) value axis
                chart.NSeries[1].PlotOnSecondAxis = true;

                // Ensure the chart actually has a secondary value axis
                if (!chart.HasAxis(AxisType.Value, false))
                {
                    Console.WriteLine("The chart does not have a secondary value axis. Exiting.");
                    return;
                }

                // Configure primary value axis scaling
                Axis primaryAxis = chart.ValueAxis;
                primaryAxis.IsAutomaticMinValue = false;
                primaryAxis.MinValue = 0;
                primaryAxis.IsAutomaticMaxValue = false;
                primaryAxis.MaxValue = 200;
                primaryAxis.IsAutomaticMajorUnit = false;
                primaryAxis.MajorUnit = 25;

                // Align secondary axis scaling with primary axis
                Axis secondaryAxis = chart.SecondValueAxis;
                secondaryAxis.IsAutomaticMinValue = false;
                secondaryAxis.MinValue = primaryAxis.MinValue;
                secondaryAxis.IsAutomaticMaxValue = false;
                secondaryAxis.MaxValue = primaryAxis.MaxValue;
                secondaryAxis.IsAutomaticMajorUnit = false;
                secondaryAxis.MajorUnit = primaryAxis.MajorUnit;

                // Optional: make secondary axis visible and give it a title
                secondaryAxis.IsVisible = true;
                secondaryAxis.Title.Text = "Profit (Secondary Axis)";

                // Save the workbook
                string outputPath = "ChartWithAlignedSecondaryAxis.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
