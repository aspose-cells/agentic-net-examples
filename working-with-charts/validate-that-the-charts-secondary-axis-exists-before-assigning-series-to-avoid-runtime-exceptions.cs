// Title: How to verify and create a secondary value axis before plotting a series in an Aspose.Cells column chart (C#)
// Common Searches: Aspose.Cells C# check if secondary axis exists before assigning series | C# Aspose.Cells column chart add secondary axis to avoid runtime exception | Enable secondary value axis in Aspose.Cells chart programmatically | Plot profit series on secondary axis using Aspose.Cells C# example | Aspose.Cells chart.HasAxis method usage for secondary axis validation
// Tags: assign series to second value axis Aspose.Cells | secondary axis existence check Aspose.Cells | secondary axis visibility enable Aspose.Cells | secondary axis title and range customization Aspose.Cells | column chart secondary axis handling C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartSecondaryAxisValidation
{
    // The sample creates a workbook, adds sample data and a column chart, then uses chart.HasAxis to verify the presence of a secondary value axis. If missing, it makes the secondary axis visible, assigns the second series to that axis, customizes the axis title and range, and saves the workbook as an XLSX file.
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
                // Category column
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");

                // Primary series data (e.g., Sales)
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);

                // Secondary series data (e.g., Profit)
                sheet.Cells["C1"].PutValue("Profit");
                sheet.Cells["C2"].PutValue(30);
                sheet.Cells["C3"].PutValue(45);
                sheet.Cells["C4"].PutValue(60);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the primary series (Sales) – this will be plotted on the primary axis by default
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries[0].Name = "Sales";

                // Add the secondary series (Profit) – we will attempt to plot it on the secondary axis
                chart.NSeries.Add("C2:C4", true);
                chart.NSeries[1].Name = "Profit";

                // Assign category (X) data for both series
                chart.NSeries.CategoryData = "A2:A4";

                // Validate that a secondary value axis exists before assigning the series to it
                bool hasSecondaryValueAxis = chart.HasAxis(AxisType.Value, false);

                if (!hasSecondaryValueAxis)
                {
                    Console.WriteLine("Secondary value axis does not exist. Enabling it now.");
                    // Make the secondary axis visible – this creates the axis internally
                    chart.SecondValueAxis.IsVisible = true;
                }
                else
                {
                    Console.WriteLine("Secondary value axis already exists.");
                }

                // After ensuring the secondary axis exists, assign the second series to it
                chart.NSeries[1].PlotOnSecondAxis = true;

                // Optional: customize the secondary axis (e.g., title, min/max)
                Axis secondaryAxis = chart.SecondValueAxis;
                secondaryAxis.Title.Text = "Profit (Secondary Axis)";
                secondaryAxis.IsAutomaticMinValue = false;
                secondaryAxis.MinValue = 0;
                secondaryAxis.IsAutomaticMaxValue = false;
                secondaryAxis.MaxValue = 100;

                // Save the workbook
                string outputPath = "ChartWithValidatedSecondaryAxis.xlsx";
                workbook.Save(outputPath);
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
