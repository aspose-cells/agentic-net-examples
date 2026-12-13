// Title: Create a column chart with a logarithmic primary Y‑axis using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set primary value axis to logarithmic scale | How to enable log scale on Y axis for a column chart in Aspose.Cells | C# Aspose.Cells chart with large numeric range using log Y axis | Set minimum and maximum values for a logarithmic axis in Aspose.Cells | Create Excel column chart with log Y axis using Aspose.Cells .NET
// Tags: logarithmic primary value axis Aspose.Cells | column chart log scale .NET | set axis min max Aspose.Cells | Excel chart large value range log axis | Aspose.Cells chart axis configuration

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ApplyLogarithmicScale
{
    // The example creates a workbook, adds categorical data spanning several orders of magnitude, inserts a column chart, and configures the chart's primary Y (value) axis to use a logarithmic scale with explicit minimum and maximum values, then saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (or load an existing one if you have a source file)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data with a wide range of values
                // Category column
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Low");
                sheet.Cells["A3"].PutValue("Medium");
                sheet.Cells["A4"].PutValue("High");
                sheet.Cells["A5"].PutValue("Very High");

                // Values column (large range)
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(10);          // Low
                sheet.Cells["B3"].PutValue(500);        // Medium
                sheet.Cells["B4"].PutValue(25000);      // High
                sheet.Cells["B5"].PutValue(1250000);    // Very High

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart (including both categories and values)
                chart.SetChartDataRange("A1:B5", true);

                // Access the primary Y axis (ValueAxis) and enable logarithmic scaling
                Axis primaryValueAxis = chart.ValueAxis;
                primaryValueAxis.IsLogarithmic = true;

                // Optional: set minimum and maximum values to improve readability
                // These values are in the same units as the data (not log values)
                primaryValueAxis.IsAutomaticMinValue = false;
                primaryValueAxis.MinValue = 1;          // Log scale cannot have zero or negative min
                primaryValueAxis.IsAutomaticMaxValue = false;
                primaryValueAxis.MaxValue = 2000000;   // Slightly above the highest data point

                // Optional: set major unit for the log scale (e.g., each major tick represents a factor of 10)
                // Aspose.Cells does not expose a direct property for log major unit; the axis will auto‑scale.

                // Add titles for clarity
                chart.Title.Text = "Sample Data with Logarithmic Y Axis";
                chart.CategoryAxis.Title.Text = "Category";
                primaryValueAxis.Title.Text = "Value (Log Scale)";

                // Save the workbook to a file
                string outputPath = "LogarithmicScaleChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Primary Y axis is set to logarithmic scale.");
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
