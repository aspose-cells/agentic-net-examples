using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartLayoutAndFreezeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate sample data that will be used for the chart.
                //    Column A – Category (axis labels)
                //    Column B – Values
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["B5"].PutValue(200);

                // -----------------------------------------------------------------
                // 3. Add a column chart that uses the data above.
                // -----------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B5", true);               // Values
                chart.NSeries.CategoryData = "A2:A5";           // Axis labels (categories)

                // -----------------------------------------------------------------
                // 4. Adjust the chart layout.
                //    - Turn off automatic sizing for the plot area.
                //    - Enable inner mode so the size excludes tick marks and axis labels.
                //    - Manually set the plot area size and position using ratio properties.
                // -----------------------------------------------------------------
                PlotArea plotArea = chart.PlotArea;
                plotArea.IsAutomaticSize = false;   // Disable auto‑size
                plotArea.IsInnerMode = true;        // Exclude tick marks/labels from size

                // Set the plot area to occupy 70% width and 60% height of the chart,
                // starting 15% from the left and 20% from the top.
                plotArea.XRatioToChart = 0.15;
                plotArea.YRatioToChart = 0.20;
                plotArea.WidthRatioToChart = 0.70;
                plotArea.HeightRatioToChart = 0.60;

                // Optional visual styling for the plot area.
                plotArea.Area.FillFormat.FillType = FillType.Solid;
                plotArea.Area.FillFormat.SolidFill.Color = Color.LightYellow;
                plotArea.Border.Color = Color.DarkGray;

                // -----------------------------------------------------------------
                // 5. Freeze the rows that contain the axis labels (Category column).
                //    Freeze the first row (header) so labels stay visible while scrolling.
                // -----------------------------------------------------------------
                // FreezePanes(row, column, freezedRows, freezedColumns)
                // Freeze the first row (row index 0) by setting the first unfrozen cell at row 1.
                sheet.FreezePanes(1, 0, 1, 0);

                // -----------------------------------------------------------------
                // 6. Save the workbook.
                // -----------------------------------------------------------------
                string outFile = "ChartLayoutAndFreezeDemo.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors – do not hide failures.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}