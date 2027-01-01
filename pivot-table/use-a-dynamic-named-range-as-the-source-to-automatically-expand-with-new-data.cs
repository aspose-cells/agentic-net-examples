// Title: C# Aspose.Cells example: create a dynamic named range with OFFSET and use it as a chart data source that auto‑expands
// Common Searches: Aspose.Cells C# how to define a dynamic named range that expands with new rows using OFFSET | C# chart series referencing a named range defined by OFFSET formula in Aspose.Cells | Update Aspose.Cells column chart after appending rows by recalculating the dynamic range | Example of using COUNTA with OFFSET to create a self‑adjusting data range for a chart in Aspose.Cells .NET | How to refresh chart data automatically when the underlying table grows in Aspose.Cells
// Tags: dynamic named range OFFSET Aspose.Cells | chart series from named range C# | auto expand data range Aspose.Cells | recalculate formulas after data append Aspose.Cells | column chart using dynamic range .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace DynamicNamedRangeDemo
{
    // The sample creates a workbook, defines a dynamic named range with an OFFSET/CounTA formula that grows as rows are added, builds a column chart whose series points to that range, saves the initial file, appends additional rows, recalculates formulas so the named range expands, updates the chart series to cover the new rows, changes the chart title, and saves the updated workbook while printing the final named‑range reference.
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

                // 2. Populate initial data (Category in column A, Value in column B)
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Value");
                string[] categories = { "Apple", "Banana", "Cherry" };
                int[] values = { 30, 45, 25 };

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 2, 0].PutValue(categories[i]); // Column A
                    cells[i + 2, 1].PutValue(values[i]);    // Column B
                }

                // 3. Define a dynamic named range that expands with new rows in column A and B
                //    Formula: =OFFSET(Sheet1!$A$2,0,0,COUNTA(Sheet1!$A:$A)-1,2)
                string dynamicRangeFormula = "=OFFSET(Sheet1!$A$2,0,0,COUNTA(Sheet1!$A:$A)-1,2)";
                int nameIndex = workbook.Worksheets.Names.Add("DynamicData");
                Name dynamicName = workbook.Worksheets.Names[nameIndex];
                dynamicName.RefersTo = dynamicRangeFormula;

                // 4. Create a chart that uses the dynamic named range as its source
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Series values from column B of the dynamic range
                chart.NSeries.Add($"=DynamicData!$B$2:$B${categories.Length + 1}", true);

                // Category labels are taken automatically from column A (no explicit CategoryData needed)

                chart.Title.Text = "Initial Fruit Sales";

                // 5. Save the workbook after the first creation
                workbook.Save("DynamicNamedRange_Initial.xlsx");
                Console.WriteLine("Initial workbook saved as DynamicNamedRange_Initial.xlsx");

                // 6. Append new rows to the data table (simulating incoming data)
                string[] newCategories = { "Date", "Elderberry" };
                int[] newValues = { 40, 15 };
                int startRow = categories.Length + 2; // Row after the last existing data row

                for (int i = 0; i < newCategories.Length; i++)
                {
                    cells[startRow + i, 0].PutValue(newCategories[i]); // Column A
                    cells[startRow + i, 1].PutValue(newValues[i]);    // Column B
                }

                // 7. Recalculate formulas so that the dynamic named range reflects the new size
                workbook.CalculateFormula();

                // 8. Update the chart series to reference the expanded range.
                int totalRows = categories.Length + newCategories.Length + 1; // +1 for header row
                chart.NSeries[0].Values = $"=DynamicData!$B$2:$B${totalRows}";

                // Category data is still inferred automatically; no explicit assignment required.

                chart.Title.Text = "Fruit Sales After Adding More Data";

                // 9. Save the updated workbook
                workbook.Save("DynamicNamedRange_Updated.xlsx");
                Console.WriteLine("Updated workbook saved as DynamicNamedRange_Updated.xlsx");

                // 10. Verify the named range expands correctly by printing its address
                Console.WriteLine($"Dynamic named range now refers to: {dynamicName.RefersTo}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
