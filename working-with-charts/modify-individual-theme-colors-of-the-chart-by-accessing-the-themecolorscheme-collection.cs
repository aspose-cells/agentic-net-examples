// Title: How to modify individual chart theme colors in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells set custom accent colors for a chart in C# | Change Excel chart theme colors programmatically with Aspose.Cells .NET | Apply specific ThemeColorType values to chart series using Aspose.Cells | C# code to update workbook theme palette and reflect on chart colors | How to use SetThemeColor and GetThemeColor with Aspose.Cells chart series | Customize column chart series colors via workbook theme in Aspose.Cells
// Tags: Aspose.Cells SetThemeColor API | modify chart theme palette .NET | custom chart accent colors Excel Aspose | C# workbook theme color customization | apply theme colors to chart series Aspose.Cells | Excel chart color scheme programmatic change

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ThemeColorChartDemo
{
    // The example creates a workbook with sample data, adds a column chart, changes the workbook's theme accent colors using SetThemeColor, assigns those theme colors to each chart series, and saves the file as ChartWithModifiedThemeColors.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "ChartWithModifiedThemeColors.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and populate sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Series 1");
                cells["C1"].PutValue("Series 2");

                // Data
                string[] categories = { "Jan", "Feb", "Mar", "Apr" };
                double[] series1 = { 10, 20, 30, 40 };
                double[] series2 = { 15, 25, 35, 45 };

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 2, 0].PutValue(categories[i]); // Column A
                    cells[i + 2, 1].PutValue(series1[i]);   // Column B
                    cells[i + 2, 2].PutValue(series2[i]);   // Column C
                }

                // ------------------------------------------------------------
                // 2. Add a column chart that uses the data above
                // ------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart
                chart.NSeries.Add("B2:C5", true);          // Values
                chart.NSeries.CategoryData = "A2:A5";      // Categories

                // Give the chart a title
                chart.Title.Text = "Quarterly Sales";

                // ------------------------------------------------------------
                // 3. Modify individual theme colors that the chart will use
                // ------------------------------------------------------------
                workbook.SetThemeColor(ThemeColorType.Accent1, Color.FromArgb(0, 112, 192));   // Deep teal
                workbook.SetThemeColor(ThemeColorType.Accent2, Color.FromArgb(255, 140, 0));   // Warm orange
                workbook.SetThemeColor(ThemeColorType.Accent3, Color.FromArgb(112, 48, 160)); // Soft violet

                Console.WriteLine("Modified Theme Colors:");
                Console.WriteLine($"Accent1: {workbook.GetThemeColor(ThemeColorType.Accent1)}");
                Console.WriteLine($"Accent2: {workbook.GetThemeColor(ThemeColorType.Accent2)}");
                Console.WriteLine($"Accent3: {workbook.GetThemeColor(ThemeColorType.Accent3)}");

                // ------------------------------------------------------------
                // 4. Force the chart series to use the modified theme colors
                // ------------------------------------------------------------
                // Series 1 -> Accent1
                Series series1Obj = chart.NSeries[0];
                series1Obj.Area.FillFormat.Pattern = FillPattern.Solid;
                series1Obj.Area.ForegroundColor = workbook.GetThemeColor(ThemeColorType.Accent1);

                // Series 2 -> Accent2
                Series series2Obj = chart.NSeries[1];
                series2Obj.Area.FillFormat.Pattern = FillPattern.Solid;
                series2Obj.Area.ForegroundColor = workbook.GetThemeColor(ThemeColorType.Accent2);

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any unexpected error will be printed to the console.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
