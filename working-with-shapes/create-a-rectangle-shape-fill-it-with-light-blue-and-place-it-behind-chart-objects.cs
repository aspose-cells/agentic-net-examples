using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace AsposeCellsRectangleBehindChart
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
                // 1. Populate some sample data for the chart
                // -------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                for (int i = 2; i <= 6; i++)
                {
                    sheet.Cells[$"A{i}"].PutValue($"Item {i - 1}");
                    sheet.Cells[$"B{i}"].PutValue(i * 10);
                }

                // -------------------------------------------------
                // 2. Add a rectangle shape (will be placed behind the chart)
                // -------------------------------------------------
                // Parameters: upper left row, top offset, upper left column, left offset, height, width
                Shape rectangle = sheet.Shapes.AddRectangle(2, 0, 2, 0, 200, 300);
                rectangle.Fill.FillType = FillType.Solid;
                rectangle.Fill.SolidFill.Color = Color.LightBlue;
                rectangle.HasLine = false;
                // Lower Z‑order (added before the chart)
                rectangle.ZOrderPosition = 0;

                // -------------------------------------------------
                // 3. Add a column chart covering the data range
                // -------------------------------------------------
                // Add the chart (top‑left row, top‑left column, bottom‑right row, bottom‑right column)
                int chartIndex = sheet.Charts.Add(ChartType.Column, 8, 0, 20, 7);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B6", true);
                chart.NSeries.CategoryData = "A2:A6";

                // Save the workbook
                string outputPath = "RectangleBehindChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}