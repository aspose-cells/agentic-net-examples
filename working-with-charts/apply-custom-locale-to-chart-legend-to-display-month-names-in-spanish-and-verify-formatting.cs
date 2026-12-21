// Title: Localize chart legend month names to Spanish with custom number format in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# display month names in Spanish on chart legend | How to apply [$-es-ES]mmm number format to chart categories in .NET | Set workbook CultureInfo to es-ES for localized chart legends using Aspose.Cells | Verify formatted month name after saving and reloading an Excel file with Aspose.Cells | Create a pie chart with Spanish month names in the legend using Aspose.Cells
// Tags: apply spanish custom number format to chart legend | set workbook cultureinfo es-es Aspose.Cells | pie chart legend month names localization | custom number format [$-es-ES]mmm Aspose.Cells | verify cell string value after workbook save

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartSpanishLegend
{
    // The example creates a workbook, sets its CultureInfo to "es-ES", populates a column with the first day of each month and sample numeric data, applies the custom number format "[$-es-ES]mmm" so month names appear in Spanish, builds a pie chart that uses these dates as category labels shown in the legend, saves the file, and reads back the formatted month name before and after reloading to confirm the localization.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and set its culture to Spanish (Spain)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                workbook.Settings.CultureInfo = new CultureInfo("es-ES");

                Worksheet sheet = workbook.Worksheets[0];

                // ---------------------------------------------------------------
                // 2. Populate the worksheet with dates (first day of each month) 
                //    and some sample numeric data
                // ---------------------------------------------------------------
                for (int i = 0; i < 12; i++)
                {
                    // Column A – dates (1st of each month, 2023)
                    DateTime dt = new DateTime(2023, i + 1, 1);
                    sheet.Cells[i, 0].PutValue(dt);

                    // Column B – sample values
                    sheet.Cells[i, 1].PutValue(10 + i * 5);
                }

                // ---------------------------------------------------------------
                // 3. Apply a Spanish month number format to the date column.
                //    The format string "[$-es-ES]mmm" forces month names in Spanish.
                // ---------------------------------------------------------------
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Custom = "[$-es-ES]mmm";
                StyleFlag flag = new StyleFlag { NumberFormat = true };
                sheet.Cells.CreateRange("A1:A12").ApplyStyle(dateStyle, flag);

                // ---------------------------------------------------------------
                // 4. Create a Pie chart – each slice will represent a month.
                //    The legend of a Pie chart displays the category (date) names.
                // ---------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Pie, 5, 0, 20, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Values series
                chart.NSeries.Add("B1:B12", true);
                // Categories (dates) – will be shown in the legend
                chart.NSeries.CategoryData = "A1:A12";

                // Optional: place the legend on the right side
                chart.Legend.Position = LegendPositionType.Right;

                // ---------------------------------------------------------------
                // 5. Save the workbook
                // ---------------------------------------------------------------
                string outFile = "ChartSpanishLegend.xlsx";
                workbook.Save(outFile);
                Console.WriteLine($"Workbook saved to '{outFile}'.");

                // ---------------------------------------------------------------
                // 6. Verification – read back the formatted month name of the first cell
                // ---------------------------------------------------------------
                string firstMonthName = sheet.Cells["A1"].StringValue; // respects the applied style
                Console.WriteLine($"First month displayed in the worksheet (and legend): {firstMonthName}");

                // Additional verification: load the file again and read the same cell
                if (File.Exists(outFile))
                {
                    try
                    {
                        Workbook loaded = new Workbook(outFile);
                        string loadedMonthName = loaded.Worksheets[0].Cells["A1"].StringValue;
                        Console.WriteLine($"After reloading, first month name is: {loadedMonthName}");
                    }
                    catch (Exception loadEx)
                    {
                        Console.WriteLine($"Error loading workbook: {loadEx.Message}");
                    }
                }
                else
                {
                    Console.WriteLine($"File '{outFile}' was not found for verification.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
