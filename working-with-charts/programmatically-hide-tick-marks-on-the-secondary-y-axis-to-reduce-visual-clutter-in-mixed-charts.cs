// Title: How to hide tick marks on the secondary Y‑axis in a mixed column‑line chart using Aspose.Cells for .NET
// Common Searches: Aspose.Cells hide secondary Y axis tick marks C# | remove major and minor tick marks from secondary value axis in mixed chart Aspose.Cells | C# Aspose.Cells hide axis line and title on secondary Y axis | disable secondary axis tick marks in column line chart Aspose.Cells | Aspose.Cells chart secondary value axis formatting without tick marks | mixed chart hide secondary Y axis markers Aspose.Cells .NET
// Tags: secondary value axis tick mark removal Aspose.Cells | mixed column line chart axis customization C# | hide secondary Y axis line Aspose.Cells | disable major minor tick marks Aspose.Cells chart | Aspose.Cells chart secondary axis formatting

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace HideSecondaryYAxisTickMarks
{
    // The example creates a workbook with sales and profit data, adds a mixed column‑line chart, plots the profit series on the secondary Y‑axis, and then hides the major and minor tick marks, the axis line, and the axis title of that secondary axis before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Populate sample data for a mixed chart (Column + Line)
                // ------------------------------------------------------------
                // Categories (X‑axis)
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");

                // Primary series – Column (e.g., Sales)
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["B5"].PutValue(200);

                // Secondary series – Line (e.g., Profit)
                sheet.Cells["C1"].PutValue("Profit");
                sheet.Cells["C2"].PutValue(30);
                sheet.Cells["C3"].PutValue(45);
                sheet.Cells["C4"].PutValue(55);
                sheet.Cells["C5"].PutValue(70);

                // ------------------------------------------------------------
                // Add a mixed chart (Column + Line) to the worksheet
                // ------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // First series (column) – uses primary Y axis by default
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries[0].Name = "Sales";

                // Second series (line) – will be plotted on secondary Y axis
                chart.NSeries.Add("C2:C5", true);
                chart.NSeries[1].Name = "Profit";
                chart.NSeries[1].PlotOnSecondAxis = true; // Enable secondary axis for this series

                // Set category (X) data for both series
                chart.NSeries.CategoryData = "A2:A5";

                // ------------------------------------------------------------
                // Hide tick marks on the secondary Y axis
                // ------------------------------------------------------------
                // Ensure the chart actually has a secondary value axis
                if (chart.HasAxis(AxisType.Value, false))
                {
                    Axis secondaryValueAxis = chart.SecondValueAxis;

                    // Hide major and minor tick marks
                    secondaryValueAxis.MajorTickMark = TickMarkType.None;
                    secondaryValueAxis.MinorTickMark = TickMarkType.None;

                    // Optionally hide the axis line itself for a cleaner look
                    secondaryValueAxis.AxisLine.IsVisible = false;

                    // You may also want to hide the axis title if it exists
                    secondaryValueAxis.Title.IsVisible = false;
                }
                else
                {
                    Console.WriteLine("The chart does not contain a secondary value axis.");
                }

                // ------------------------------------------------------------
                // Optional: customize primary axis for comparison
                // ------------------------------------------------------------
                chart.ValueAxis.Title.Text = "Sales (Units)";
                chart.SecondValueAxis.Title.Text = "Profit (Units)";

                // ------------------------------------------------------------
                // Save the workbook
                // ------------------------------------------------------------
                string outputPath = "MixedChart_WithHiddenSecondaryYAxisTickMarks.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
