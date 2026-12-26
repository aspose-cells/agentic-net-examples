using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartCategoryFilterDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to output file
            string outputPath = "ChartFilteredByCategory.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data with some categories containing the word "Total"
                // Header row
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                // Data rows
                string[] categories = new string[]
                {
                    "Jan", "Feb", "Mar Total", "Apr", "May Total", "Jun", "Jul", "Aug Total", "Sep", "Oct"
                };
                int[] values = new int[] { 10, 15, 20, 12, 18, 22, 17, 19, 14, 16 };

                for (int i = 0; i < categories.Length; i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(categories[i]); // Column A
                    sheet.Cells[i + 2, 1].PutValue(values[i]);   // Column B
                }

                // Prepare filtered data (exclude categories containing "Total")
                int filteredRow = 2; // start from row 2 (zero‑based index 1)
                for (int i = 0; i < categories.Length; i++)
                {
                    if (categories[i].IndexOf("Total", StringComparison.OrdinalIgnoreCase) >= 0)
                        continue; // skip this entry

                    // Write filtered values to columns C (values) and D (categories)
                    sheet.Cells[filteredRow, 2].PutValue(values[i]);      // Column C
                    sheet.Cells[filteredRow, 3].PutValue(categories[i]); // Column D
                    filteredRow++;
                }

                int lastFilteredRow = filteredRow - 1; // last row with filtered data

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 12, 0, 30, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart series using the filtered range
                // Values are in column C, categories in column D
                chart.NSeries.Add($"C2:C{lastFilteredRow}", true);
                chart.NSeries.CategoryData = $"D2:D{lastFilteredRow}";

                // Optional: give the chart a title
                chart.Title.Text = "Sales (Categories containing \"Total\" are hidden)";

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}