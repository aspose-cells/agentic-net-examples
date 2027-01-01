// Title: Set a specific worksheet range as the category axis for a column chart with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells assign X‑axis labels from a worksheet range | how to bind chart category axis to cells A2:A5 using Aspose.Cells | Aspose.Cells column chart NSeries.CategoryData example in .NET | set chart category axis range programmatically with Aspose.Cells C# | using Aspose.Cells to map worksheet cells to chart axis labels
// Tags: set chart category axis range Aspose.Cells | Aspose.Cells NSeries.CategoryData property C# | column chart axis labels from worksheet cells | populate Excel chart categories using cell range | C# Aspose.Cells chart data binding example

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsCategoryAxisDemo
{
    // The sample creates a workbook, fills columns A and B with month names and sales values, adds a column chart, sets the series values to B2:B5, assigns the category axis labels to the range A2:A5 via the NSeries.CategoryData property, names the series, and saves the file as an XLSX workbook.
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
                // Column A will be used as the category axis (e.g., months)
                // Column B will contain the values for the series
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Sales");

                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");

                sheet.Cells["B2"].PutValue(1200);
                sheet.Cells["B3"].PutValue(1500);
                sheet.Cells["B4"].PutValue(1800);
                sheet.Cells["B5"].PutValue(1600);

                // Add a column chart to the worksheet
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the series (values)
                chart.NSeries.Add("B2:B5", true);

                // Assign a specific cell range to serve as the chart's category axis values
                // This tells the chart to use A2:A5 as the categories (X‑axis labels)
                chart.NSeries.CategoryData = "A2:A5";

                // Optional: give the series a name that will appear in the legend
                chart.NSeries[0].Name = "Quarterly Sales";

                // Save the workbook to a file
                string outputPath = "CategoryAxisDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The chart uses cells A2:A5 as the category axis values.");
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
