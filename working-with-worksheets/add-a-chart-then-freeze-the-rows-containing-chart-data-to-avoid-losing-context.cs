using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartFreezeDemo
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
                sheet.Name = "DataSheet";

                // Populate sample data (rows 1-10, columns A-C)
                // Header
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value1");
                sheet.Cells["C1"].PutValue("Value2");

                // Data rows
                string[] categories = { "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct" };
                Random rnd = new Random();
                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Excel rows are 1‑based; row 2 is first data row
                    sheet.Cells[row, 0].PutValue(categories[i]);               // Column A
                    sheet.Cells[row, 1].PutValue(rnd.Next(10, 100));           // Column B
                    sheet.Cells[row, 2].PutValue(rnd.Next(10, 100));           // Column C
                }

                // Add a column chart that uses the data range B2:C11
                int chartIndex = sheet.Charts.Add(ChartType.Column, 12, 0, 26, 8);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Sample Column Chart";

                // Define the data source for the chart
                // Series 1: Values from B2:B11 (Value1)
                chart.NSeries.Add("B2:B11", true);
                // Series 2: Values from C2:C11 (Value2)
                chart.NSeries.Add("C2:C11", true);

                // Set the category axis labels (A2:A11)
                chart.NSeries.CategoryData = "A2:A11";

                // Optional: style the chart
                chart.Legend.Position = LegendPositionType.Bottom;

                // Freeze the rows that contain the chart data (rows 1‑11)
                // Freeze panes at cell A12 so rows 1‑11 stay visible while scrolling
                // Parameters: row index (0‑based), column index (0‑based), freezedRows, freezedColumns
                // Here we freeze 11 rows and 0 columns.
                sheet.FreezePanes(11, 0, 11, 0);

                // Save the workbook to a file
                string outputPath = Path.Combine(Environment.CurrentDirectory, "ChartWithFreeze.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}