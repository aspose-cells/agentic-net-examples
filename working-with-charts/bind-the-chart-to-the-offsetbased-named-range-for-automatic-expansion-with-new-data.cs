using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartOffsetBinding
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // 2. Populate initial data (Categories in column A, Values in column B)
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                string[] categories = { "A", "B", "C", "D" };
                double[] values = { 10, 20, 30, 40 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    sheet.Cells[row, 0].PutValue(categories[i]); // Column A
                    sheet.Cells[row, 1].PutValue(values[i]);    // Column B
                }

                // 3. Define OFFSET‑based named ranges for dynamic data expansion
                string dataRangeFormula = "=OFFSET(DataSheet!$B$2,0,0,COUNTA(DataSheet!$B$2:$B$1000),1)";
                string categoryRangeFormula = "=OFFSET(DataSheet!$A$2,0,0,COUNTA(DataSheet!$A$2:$A$1000),1)";

                int dataRangeIndex = workbook.Worksheets.Names.Add("DataRange");
                Name dataRangeName = workbook.Worksheets.Names[dataRangeIndex];
                dataRangeName.RefersTo = dataRangeFormula;

                int categoryRangeIndex = workbook.Worksheets.Names.Add("CategoryRange");
                Name categoryRangeName = workbook.Worksheets.Names[categoryRangeIndex];
                categoryRangeName.RefersTo = categoryRangeFormula;

                // 4. Add a column chart and bind it to the named ranges
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Dynamic Data Chart";

                // Bind the series to the named range. The second parameter (true) indicates that the series is vertical.
                chart.NSeries.Add("DataRange", true);
                // Set category data for the series (CategoryData belongs to NSeries collection, not individual Series)
                chart.NSeries.CategoryData = "CategoryRange";

                // Optional: format the chart a bit
                chart.ShowLegend = false;
                chart.CategoryAxis.Title.Text = "Category";
                chart.ValueAxis.Title.Text = "Value";

                // 5. Save the workbook after the initial setup
                string initialFile = "Chart_With_Offset_Range_Initial.xlsx";
                workbook.Save(initialFile, SaveFormat.Xlsx);
                Console.WriteLine($"Initial workbook saved to '{initialFile}'. Chart is bound to OFFSET‑based named ranges.");

                // 6. Append new data rows to demonstrate automatic chart expansion
                string[] newCategories = { "E", "F", "G" };
                double[] newValues = { 50, 60, 70 };

                for (int i = 0; i < newCategories.Length; i++)
                {
                    int row = categories.Length + i + 2; // Continue after existing rows
                    sheet.Cells[row, 0].PutValue(newCategories[i]); // Column A
                    sheet.Cells[row, 1].PutValue(newValues[i]);    // Column B
                }

                // 7. Save the workbook again; the chart will now reflect the added rows automatically
                string expandedFile = "Chart_With_Offset_Range_Expanded.xlsx";
                workbook.Save(expandedFile, SaveFormat.Xlsx);
                Console.WriteLine($"Expanded workbook saved to '{expandedFile}'. Chart now includes the newly added data.");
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