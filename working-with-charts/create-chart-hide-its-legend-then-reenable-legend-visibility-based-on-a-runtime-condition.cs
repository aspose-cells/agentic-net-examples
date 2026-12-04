// Title: Create an Excel column chart with a hidden legend and enable it conditionally at runtime using Aspose.Cells for .NET
// Common Searches: Aspose.Cells hide chart legend in C# and show it based on a command line argument | how to toggle Excel chart legend visibility at runtime with Aspose.Cells .NET | C# example for using Legend.IsDeleted property in an Aspose.Cells chart | conditionally display a chart legend when generating an Excel file with Aspose.Cells | programmatically hide and unhide a chart legend in an Aspose.Cells workbook
// Tags: Aspose.Cells chart legend control | Aspose.Cells column chart generation | Aspose.Cells conditional legend display | Excel workbook chart customization | Aspose.Cells Legend.IsDeleted usage

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// This C# example creates a new workbook, adds a column chart from sample data, initially hides the chart legend by setting Legend.IsDeleted to true, then checks for a "showlegend" command‑line argument and re‑enables the legend if present before saving the file as ChartLegendToggle.xlsx.
class Program
{
    static void Main(string[] args)
    {
        // Determine whether the legend should be shown.
        // Pass "showlegend" as the first command‑line argument to enable it.
        bool showLegend = false;
        if (args.Length > 0 && args[0].Equals("showlegend", StringComparison.OrdinalIgnoreCase))
        {
            showLegend = true;
        }

        try
        {
            // Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for the chart.
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["A4"].PutValue("C");

            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["B4"].PutValue(30);

            // Add a column chart to the worksheet.
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data source for the chart.
            chart.NSeries.Add("B2:B4", true);          // Values
            chart.NSeries.CategoryData = "A2:A4";      // Categories

            // Hide the legend initially.
            chart.Legend.IsDeleted = true;

            // Runtime condition: re‑enable the legend if requested.
            if (showLegend)
            {
                chart.Legend.IsDeleted = false;
            }

            // Save the workbook.
            const string outputFile = "ChartLegendToggle.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to \"{outputFile}\".");
            Console.WriteLine($"Legend visible: {!chart.Legend.IsDeleted}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the chart:");
            Console.WriteLine(ex.Message);
        }
    }
}
