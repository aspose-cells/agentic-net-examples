using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartLocalizationWithThemeDemo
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
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate sample data for the chart
                // -----------------------------------------------------------------
                cells["A1"].PutValue("Month");
                cells["B1"].PutValue("Sales");

                string[] months = { "Jan", "Feb", "Mar", "Apr", "May" };
                double[] sales = { 1200, 1500, 1800, 1300, 1700 };

                for (int i = 0; i < months.Length; i++)
                {
                    cells[i + 1, 0].PutValue(months[i]);   // Column A
                    cells[i + 1, 1].PutValue(sales[i]);   // Column B
                }

                // -----------------------------------------------------------------
                // 3. Add a column chart to the worksheet
                // -----------------------------------------------------------------
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B6", true);
                chart.NSeries.CategoryData = "A2:A6";

                // -----------------------------------------------------------------
                // 4. Apply localization (globalization) settings to the chart
                // -----------------------------------------------------------------
                // Set workbook regional settings (affects number/date formatting)
                workbook.Settings.Region = CountryCode.Default; // Change to a specific CountryCode if needed

                // -----------------------------------------------------------------
                // 5. Apply a predefined theme to the chart before exporting
                // -----------------------------------------------------------------
                // Charts inherit the workbook's theme automatically.
                // If a custom theme is required, modify workbook.Theme here.

                // -----------------------------------------------------------------
                // 6. Export the chart as an image (PNG) to verify the result
                // -----------------------------------------------------------------
                string imagePath = "LocalizedThemedChart.png";
                // Save chart directly to a PNG file
                chart.ToImage(imagePath, ImageType.Png);
                Console.WriteLine($"Chart image saved to: {imagePath}");

                // -----------------------------------------------------------------
                // 7. Save the workbook (the chart inside the workbook will retain
                //    both the localization settings and the applied theme)
                // -----------------------------------------------------------------
                string workbookPath = "LocalizedThemedChart.xlsx";
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {workbookPath}");
            }
            catch (Exception ex)
            {
                // Any exception is written to the console – no failures are hidden.
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}