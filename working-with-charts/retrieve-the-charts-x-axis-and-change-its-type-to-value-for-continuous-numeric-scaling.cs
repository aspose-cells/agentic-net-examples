// Title: Changing the X‑axis of an Excel column chart to a continuous numeric value axis with Aspose.Cells for .NET
// Common Searches: Aspose.Cells .NET set chart X axis to numeric value axis | retrieve chart CategoryAxis and change to CategoryScale in C# | convert Excel chart category axis to continuous numeric scaling using Aspose | C# code to modify Excel chart X axis type to value axis with Aspose.Cells | how to force chart recalculation after changing axis type in Aspose.Cells
// Tags: Aspose.Cells chart X axis value scaling | CategoryAxis CategoryType CategoryScale .NET | continuous numeric axis for Excel chart | C# modify Excel chart axis type | force chart recalculation Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartAxisDemo
{
    // The example creates a workbook, fills column A with numeric categories and column B with values, adds a column chart, accesses its CategoryAxis, sets the CategoryType to CategoryScale for continuous numeric scaling, forces chart recalculation, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "ChartWithNumericXAxis.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Populate sample data that will be used for the chart.
                // ------------------------------------------------------------
                // Header row
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                // Sample numeric categories (X‑axis) and corresponding Y values
                for (int i = 2; i <= 11; i++)
                {
                    // Numeric category (e.g., 1, 2, 3 …)
                    sheet.Cells[$"A{i}"].PutValue(i - 1);
                    // Some arbitrary Y value
                    sheet.Cells[$"B{i}"].PutValue((i - 1) * 10);
                }

                // ------------------------------------------------------------
                // 2. Add a chart that initially treats the X‑axis as a category axis.
                // ------------------------------------------------------------
                // Add a column chart (X‑axis = CategoryAxis by default)
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart
                // Category data (X) -> column A, Value data (Y) -> column B
                chart.NSeries.Add("B2:B11", true);
                chart.NSeries.CategoryData = "A2:A11";

                // ------------------------------------------------------------
                // 3. Retrieve the X‑axis (CategoryAxis) and change its type to Value.
                // ------------------------------------------------------------
                Axis xAxis = chart.CategoryAxis;

                // Before change – display current type
                Console.WriteLine($"Original X‑axis CategoryType: {xAxis.CategoryType}");

                // Change the axis type to CategoryScale for continuous numeric scaling
                xAxis.CategoryType = CategoryType.CategoryScale;

                // After change – confirm the new type
                Console.WriteLine($"Updated X‑axis CategoryType: {xAxis.CategoryType}");

                // Optional: force chart recalculation so that axis labels are regenerated
                chart.Calculate();

                // ------------------------------------------------------------
                // 4. Save the workbook.
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
