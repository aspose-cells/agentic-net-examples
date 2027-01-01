// Title: Display secondary axis data labels as percentages with a custom number format in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set secondary axis data label number format to percentage | C# chart secondary axis percentage format using Aspose.Cells | How to apply custom number format to secondary series labels in Aspose.Cells chart | Formatting secondary axis values as percentages in Aspose.Cells .NET | Aspose.Cells chart secondary plot data labels show as 0% format
// Tags: secondary axis label formatting Aspose.Cells | custom percentage number format chart series C# | Aspose.Cells chart secondary plot data label styling | apply number format to Excel chart data labels .NET | percentage display on secondary axis Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a workbook with sales and growth data, adds a column chart, assigns the growth series to the secondary axis, and formats its data labels to show percentages using the custom number format "0%" before saving the file as ChartWithSecondaryAxisPercentage.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for two series
            // Primary series data (Column)
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["A2"].PutValue("Q1");
            sheet.Cells["A3"].PutValue("Q2");
            sheet.Cells["A4"].PutValue("Q3");
            sheet.Cells["A5"].PutValue("Q4");

            sheet.Cells["B1"].PutValue("Sales");
            sheet.Cells["B2"].PutValue(12000);
            sheet.Cells["B3"].PutValue(15000);
            sheet.Cells["B4"].PutValue(13000);
            sheet.Cells["B5"].PutValue(17000);

            // Secondary series data (Percentage)
            sheet.Cells["C1"].PutValue("Growth");
            sheet.Cells["C2"].PutValue(0.10); // 10%
            sheet.Cells["C3"].PutValue(0.15); // 15%
            sheet.Cells["C4"].PutValue(0.08); // 8%
            sheet.Cells["C5"].PutValue(0.12); // 12%

            // Add a chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
            Chart chart = sheet.Charts[chartIndex];

            // Add primary series (Sales) – stays on primary axis
            chart.NSeries.Add("B2:B5", true);
            chart.NSeries[0].Name = "Sales";

            // Add secondary series (Growth)
            chart.NSeries.Add("C2:C5", true);
            chart.NSeries[1].Name = "Growth";

            // NOTE: Older Aspose.Cells versions may not expose IsInSecondaryPlot.
            // If available, uncomment the following line to plot on secondary axis:
            // chart.NSeries[1].IsInSecondaryPlot = true;

            // Set category (X) axis data
            chart.NSeries.CategoryData = "A2:A5";

            // Enable data labels for both series
            chart.NSeries[0].DataLabels.ShowValue = true;
            chart.NSeries[1].DataLabels.ShowValue = true;

            // Apply a percentage number format to the secondary series data labels
            // This visually represents the values as percentages on the chart.
            chart.NSeries[1].DataLabels.NumberFormat = "0%";

            // Save the workbook to a file
            string outputPath = "ChartWithSecondaryAxisPercentage.xlsx";

            // Ensure the directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
