// Title: How to set a chart's category axis from a string array using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set custom category labels for a column chart using a string array | assign category axis values from a string array in an Aspose.Cells chart | C# example for setting NSeries.CategoryData with month names | create Excel column chart with custom axis labels programmatically using Aspose.Cells | Aspose.Cells chart axis labels from a string array without referencing worksheet cells
// Tags: set NSeries.CategoryData Aspose.Cells | custom chart category axis C# | column chart string array categories Aspose.Cells | generate chart axis labels programmatically Aspose.Cells | save workbook as XLSX Aspose.Cells | initialize chart and assign series values Aspose.Cells

using System;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SetChartCategoryAxisFromArray
{
    // This example creates a new workbook, writes numeric values to cells B2:B4, defines a string array of month names, adds a column chart, sets the series values range, builds a category data string in the required {"Jan","Feb","Mar"} format, assigns it to the chart's NSeries.CategoryData property, forces chart calculation, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some numeric data for the series (values)
                // We'll put values in column B (B2:B4)
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);

                // Define the categories we want to appear on the category axis
                string[] categories = new string[] { "Jan", "Feb", "Mar" };

                // Add a column chart to the worksheet
                // Parameters: chart type, top row, left column, bottom row, right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the series (values)
                // Using A1 style reference; the range is B2:B4
                chart.NSeries.Add("B2:B4", true);

                // Build the category data string from the string array.
                // Aspose.Cells accepts a sequence in the form {"Jan","Feb","Mar"}
                // The sequence must be wrapped in braces and each item quoted.
                string categoryData = "={" + string.Join(",", categories.Select(c => $"\"{c}\"")) + "}";
                chart.NSeries.CategoryData = categoryData;

                // Optional: Force chart calculation so that axis texts are generated
                chart.Calculate();

                // Save the workbook to a file
                string outputPath = "ChartWithStringArrayCategories.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Category axis set to: {categoryData}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
