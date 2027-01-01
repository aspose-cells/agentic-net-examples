using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsStackedBarDemo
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
                sheet.Name = "Data";

                // 2. Populate sample data for a stacked bar chart
                //    Column A : Categories
                //    Column B : Series 1 values
                //    Column C : Series 2 values
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Series 1");
                sheet.Cells["C1"].PutValue("Series 2");

                string[] categories = { "Q1", "Q2", "Q3", "Q4" };
                int[] series1 = { 30, 20, 40, 10 };
                int[] series2 = { 20, 30, 10, 40 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // data starts at row 2
                    sheet.Cells[$"A{row}"].PutValue(categories[i]);
                    sheet.Cells[$"B{row}"].PutValue(series1[i]);
                    sheet.Cells[$"C{row}"].PutValue(series2[i]);
                }

                // 3. Add a stacked bar chart to the worksheet
                //    Position: rows 7‑25, columns 1‑10 (zero‑based indexes)
                int chartIndex = sheet.Charts.Add(ChartType.BarStacked, 6, 0, 24, 9);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Quarterly Sales (Stacked Bar)";

                // 4. Set the data source for the chart
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries[0].Name = "Series 1";

                chart.NSeries.Add("C2:C5", true);
                chart.NSeries[1].Name = "Series 2";

                chart.NSeries.CategoryData = "A2:A5";

                // 5. Configure data labels for each series
                foreach (Series ser in chart.NSeries)
                {
                    ser.DataLabels.ShowValue = true;
                    ser.DataLabels.ShowPercentage = true;
                    ser.DataLabels.Position = LabelPositionType.InsideBase;
                    ser.DataLabels.IsAutoText = true;

                    // Manual shape resizing for data labels
                    ser.DataLabels.IsResizeShapeToFitText = false;
                    ser.DataLabels.Width = 80;   // points
                    ser.DataLabels.Height = 30; // points
                }

                // 6. Resize and position the whole chart shape
                //    Use ChartObject to access shape properties (Width, Height, Left, Top)
                chart.ChartObject.Width = 500;   // approx. 500 points
                chart.ChartObject.Height = 350;  // approx. 350 points
                chart.ChartObject.Left = 20;     // small left margin
                chart.ChartObject.Top = 20;      // small top margin

                // 7. Save the workbook
                string outFile = "StackedBarChartWithDataLabels.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}