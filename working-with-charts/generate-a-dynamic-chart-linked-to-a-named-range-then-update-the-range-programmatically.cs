// Title: Create a column chart linked to a named range and programmatically extend the range using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create column chart using a named range | extend chart data source range after adding rows with Aspose.Cells | update named range programmatically to refresh chart in Aspose.Cells | dynamic chart example Aspose.Cells .NET adding new categories | how to bind chart series to a named range in Aspose.Cells C#
// Tags: column chart linked to named range Aspose.Cells | programmatic chart range expansion Aspose.Cells | named range manipulation for charts C# Aspose.Cells | dynamic chart data update Aspose.Cells .NET | chart series source named range Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace DynamicChartDemo
{
    // The sample creates a workbook, defines a named range covering A2:B5, adds a column chart that references this range, saves the file, then appends new rows, expands the named range to A2:B7, recalculates formulas, and saves an updated workbook where the chart automatically reflects the added data.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // Step 1: Create a new workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Value");

                // Initial data (4 rows)
                string[] categories = { "Fruits", "Vegetables", "Grains", "Dairy" };
                int[] values = { 50, 30, 20, 40 };

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 2, 0].PutValue(categories[i]); // Column A
                    cells[i + 2, 1].PutValue(values[i]);    // Column B
                }

                // -----------------------------------------------------------------
                // Step 2: Define a named range that includes both categories and values.
                // -----------------------------------------------------------------
                int fullRangeIndex = workbook.Worksheets.Names.Add("FullRange");
                Name fullRangeName = workbook.Worksheets.Names[fullRangeIndex];
                fullRangeName.RefersTo = "=Sheet1!$A$2:$B$5";

                // -----------------------------------------------------------------
                // Step 3: Add a chart that uses the named range as its source.
                // -----------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 8);
                Chart chart = sheet.Charts[chartIndex];

                // The series will automatically use the first column as categories.
                chart.NSeries.Add("=Sheet1!FullRange", true);

                // Optional: set a title
                chart.Title.Text = "Initial Sales Data";

                // Save the workbook with the initial chart
                string initialFile = "DynamicChart.xlsx";
                workbook.Save(initialFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook with initial chart saved as '{initialFile}'.");

                // -----------------------------------------------------------------
                // Step 4: Programmatically add new rows and update the named range.
                // -----------------------------------------------------------------
                string[] newCategories = { "Meat", "Beverages" };
                int[] newValues = { 35, 45 };

                for (int i = 0; i < newCategories.Length; i++)
                {
                    int row = categories.Length + 2 + i; // Existing rows start at row 2 (index 1)
                    cells[row, 0].PutValue(newCategories[i]); // Column A
                    cells[row, 1].PutValue(newValues[i]);    // Column B
                }

                // Extend the named range to include the new rows (now A2:B7)
                fullRangeName.RefersTo = "=Sheet1!$A$2:$B$7";

                // Recalculate any formulas (not required for this example but kept for completeness)
                workbook.CalculateFormula();

                // Save the updated workbook
                string updatedFile = "DynamicChart_Updated.xlsx";
                workbook.Save(updatedFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook after updating the range saved as '{updatedFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
