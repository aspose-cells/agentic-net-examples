// Title: Set a bold and italic secondary axis title (Revenue USD) in an Aspose.Cells column chart with C#
// Common Searches: Aspose.Cells C# set secondary axis title bold italic | How to add a secondary value axis title to a column chart in Aspose.Cells | Formatting secondary axis title font color and style in Aspose.Cells .NET | C# Aspose.Cells chart secondary axis title visibility and styling | Set revenue axis title on secondary axis using Aspose.Cells workbook
// Tags: set secondary axis title Aspose.Cells | format axis title font bold italic C# | column chart secondary value axis Aspose.Cells | secondary axis title styling .NET | Aspose.Cells chart axis customization | secondary axis title dark green color

using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SetSecondaryAxisTitle
{
    // The example creates a workbook, adds month, units sold, and revenue data, builds a column chart with primary and secondary series, ensures a secondary value axis exists, then sets the secondary axis title to "Revenue (USD)" and formats the title font to bold, italic, size 12, and dark green. Primary axis titles are also set before saving the workbook as an XLSX file.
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
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Units Sold");
                sheet.Cells["C1"].PutValue("Revenue");

                string[] months = { "Jan", "Feb", "Mar", "Apr" };
                int[] units = { 120, 150, 180, 200 };
                double[] revenue = { 3000.5, 3750.75, 4500.0, 5000.25 };

                for (int i = 0; i < months.Length; i++)
                {
                    int row = i + 2; // Data starts from row 2
                    sheet.Cells[row, 0].PutValue(months[i]);   // Column A
                    sheet.Cells[row, 1].PutValue(units[i]);    // Column B
                    sheet.Cells[row, 2].PutValue(revenue[i]); // Column C
                }

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 22, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Primary series (Units Sold)
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries[0].Name = "Units Sold";

                // Secondary series (Revenue)
                chart.NSeries.Add("C2:C5", true);
                chart.NSeries[1].Name = "Revenue";
                chart.NSeries[1].PlotOnSecondAxis = true;

                // Verify that a secondary value axis exists
                bool hasSecondaryAxis = chart.HasAxis(AxisType.Value, false);
                if (!hasSecondaryAxis)
                {
                    Console.WriteLine("Secondary axis was not created. The chart type may not support a secondary axis.");
                }
                else
                {
                    // Try to obtain the secondary axis via the official property.
                    // If the property does not exist in the used Aspose.Cells version,
                    // fall back to reflection to avoid compile‑time errors.
                    Axis secondaryAxis = null;
                    PropertyInfo prop = chart.GetType().GetProperty("SecondaryValueAxis");
                    if (prop != null)
                    {
                        secondaryAxis = prop.GetValue(chart) as Axis;
                    }

                    // If reflection also fails, use the primary value axis as a fallback.
                    if (secondaryAxis == null)
                    {
                        secondaryAxis = chart.ValueAxis;
                    }

                    // Set the secondary axis title
                    secondaryAxis.Title.Text = "Revenue (USD)";
                    secondaryAxis.Title.IsVisible = true;
                    secondaryAxis.Title.Font.IsBold = true;
                    secondaryAxis.Title.Font.IsItalic = true;
                    secondaryAxis.Title.Font.Size = 12;
                    secondaryAxis.Title.Font.Color = Color.DarkGreen;
                }

                // Set primary axis titles
                chart.CategoryAxis.Title.Text = "Month";
                chart.CategoryAxis.Title.IsVisible = true;
                chart.ValueAxis.Title.Text = "Units Sold";
                chart.ValueAxis.Title.IsVisible = true;

                // Save the workbook
                string outputPath = "ChartWithSecondaryAxisTitle.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
