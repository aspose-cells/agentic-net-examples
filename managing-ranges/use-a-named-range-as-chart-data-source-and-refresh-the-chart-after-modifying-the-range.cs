// Title: Create a column chart with named ranges and refresh it after expanding the range using Aspose.Cells for C#
// Common Searches: Aspose.Cells C# bind a column chart to a named range and add new rows | How to refresh an Aspose.Cells chart when the underlying named range grows | Programmatically change the chart title after updating data in Aspose.Cells | Create an Excel column chart from named ranges using Aspose.Cells .NET library | Update named range reference and reflect changes in chart with Aspose.Cells
// Tags: Aspose.Cells column chart using named ranges | expand named range via Aspose.Cells API | refresh Excel chart after data change Aspose.Cells | set chart title programmatically Aspose.Cells | save workbook with updated chart Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace NamedRangeChartDemo
{
    // Demonstrates creating a workbook, defining named ranges for categories and values, adding a column chart that references those ranges, expanding the ranges after inserting a new row, updating the chart title, and saving both the initial and updated Excel files with Aspose.Cells in C#.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate data (Categories in column A, Values in column B)
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Value");

                string[] categories = { "Fruits", "Vegetables", "Grains", "Dairy" };
                double[] values = { 50, 30, 20, 40 };

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 2, 0].PutValue(categories[i]); // Column A
                    cells[i + 2, 1].PutValue(values[i]);    // Column B
                }

                // 3. Define named ranges for the data and categories
                int dataRangeIdx = workbook.Worksheets.Names.Add("DataRange");
                Name dataRange = workbook.Worksheets.Names[dataRangeIdx];
                dataRange.RefersTo = "='Sheet1'!$B$2:$B$5";

                int categoryRangeIdx = workbook.Worksheets.Names.Add("CategoryRange");
                Name categoryRange = workbook.Worksheets.Names[categoryRangeIdx];
                categoryRange.RefersTo = "='Sheet1'!$A$2:$A$5";

                // 4. Add a column chart using the named ranges (categories and values together)
                int chartIdx = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 8);
                Chart chart = sheet.Charts[chartIdx];

                // Add series with both category and value ranges
                chart.NSeries.Add("CategoryRange,DataRange", true);

                // Optional: set a title for clarity
                chart.Title.Text = "Initial Product Sales";

                // 5. Save the initial workbook
                string initialPath = "NamedRangeChart_Initial.xlsx";
                workbook.Save(initialPath, SaveFormat.Xlsx);
                Console.WriteLine($"Initial workbook saved as {initialPath}");

                // -----------------------------------------------------------------
                // 6. Modify the data range: add a new category and value
                // -----------------------------------------------------------------
                cells[6, 0].PutValue("Beverages");
                cells[6, 1].PutValue(35);

                // Expand the named ranges to include the new row
                dataRange.RefersTo = "='Sheet1'!$B$2:$B$6";
                categoryRange.RefersTo = "='Sheet1'!$A$2:$A$6";

                // 7. Update the chart title to indicate that data has changed
                chart.Title.Text = "Updated Product Sales";

                // 8. Save the final workbook
                string updatedPath = "NamedRangeChart_Updated.xlsx";
                workbook.Save(updatedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Updated workbook saved as {updatedPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine("Stack Trace: " + ex.StackTrace);
            }
        }
    }
}
