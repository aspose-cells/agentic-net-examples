using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

namespace AsposeCellsChartTitleAndFreezeRows
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate sample data that will be used for the chart.
                // -----------------------------------------------------------------
                // Header row (this row will be frozen later)
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Sales");

                // Data rows
                cells["A2"].PutValue("Q1");
                cells["B2"].PutValue(15000);
                cells["A3"].PutValue("Q2");
                cells["B3"].PutValue(21000);
                cells["A4"].PutValue("Q3");
                cells["B4"].PutValue(18000);
                cells["A5"].PutValue("Q4");
                cells["B5"].PutValue(24000);

                // -----------------------------------------------------------------
                // 3. Add a chart to the worksheet.
                // -----------------------------------------------------------------
                // Parameters: chart type, upper-left row, upper-left column, lower-right row, lower-right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart.
                chart.NSeries.Add("B2:B5", true);          // Y values
                chart.NSeries.CategoryData = "A2:A5";     // X axis labels

                // -----------------------------------------------------------------
                // 4. Set the chart title.
                // -----------------------------------------------------------------
                chart.Title.Text = "Quarterly Sales Report";
                chart.Title.IsVisible = true;
                chart.Title.Font.Name = "Calibri";
                chart.Title.Font.Size = 14;
                chart.Title.Font.Color = Color.DarkBlue;
                chart.Title.TextHorizontalAlignment = TextAlignmentType.Center;

                // -----------------------------------------------------------------
                // 5. Freeze the first row (A1:B1) so the title stays visible.
                //    FreezePanes(row, column, freezedRows, freezedColumns) freezes everything
                //    above the specified row and to the left of the specified column.
                // -----------------------------------------------------------------
                // Freeze rows above row index 1 (i.e., row 0) and no columns.
                sheet.FreezePanes(1, 0, 1, 0);

                // -----------------------------------------------------------------
                // 6. Save the workbook.
                // -----------------------------------------------------------------
                string outputPath = "ChartWithTitleAndFrozenRows.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}