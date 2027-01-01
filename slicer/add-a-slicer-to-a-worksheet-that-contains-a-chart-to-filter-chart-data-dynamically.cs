using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Tables;
using Aspose.Cells.Slicers;

namespace SlicerChartDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // 1. Populate sample data that will be used by the table and chart
                // -------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                string[] categories = { "A", "B", "C", "A", "B", "C" };
                double[] values = { 10, 20, 30, 40, 50, 60 };

                for (int i = 0; i < categories.Length; i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(categories[i]); // Column A
                    sheet.Cells[i + 2, 1].PutValue(values[i]);    // Column B
                }

                // -------------------------------------------------
                // 2. Convert the range into a structured Table (ListObject)
                // -------------------------------------------------
                int tableIndex = sheet.ListObjects.Add(0, 0, categories.Length + 1, 1, true);
                ListObject table = sheet.ListObjects[tableIndex];
                table.DisplayName = "SalesData";

                // -------------------------------------------------
                // 3. Add a chart that uses the table as its data source
                // -------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 10, 0, 30, 15);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Sales by Category";

                // Use structured references to the table columns
                chart.NSeries.Add($"{table.DisplayName}[Value]", true);
                chart.NSeries.CategoryData = $"{table.DisplayName}[Category]";

                // -------------------------------------------------
                // 4. Add a slicer linked to the "Category" column of the table
                // -------------------------------------------------
                int slicerIndex = sheet.Slicers.Add(table, table.ListColumns[0], 10, 16);
                Slicer slicer = sheet.Slicers[slicerIndex];
                slicer.Name = "CategorySlicer";
                slicer.Caption = "Category";

                // Note: The Style property is not available in some versions of Aspose.Cells.
                // If needed, you can apply a style using the appropriate API for your version.

                // -------------------------------------------------
                // 5. Save the workbook
                // -------------------------------------------------
                string outputPath = "SlicerChartDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}