using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartThemeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook (if you already have one with a chart)
            const string inputPath = "input.xlsx";

            // Path where the result will be saved
            const string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Load an existing workbook if it exists; otherwise create a new one with sample data.
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];

                    // Populate sample data for the chart
                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["A2"].PutValue("Jan");
                    sheet.Cells["A3"].PutValue("Feb");
                    sheet.Cells["A4"].PutValue("Mar");

                    sheet.Cells["B1"].PutValue("Series1");
                    sheet.Cells["B2"].PutValue(10);
                    sheet.Cells["B3"].PutValue(20);
                    sheet.Cells["B4"].PutValue(30);

                    sheet.Cells["C1"].PutValue("Series2");
                    sheet.Cells["C2"].PutValue(15);
                    sheet.Cells["C3"].PutValue(25);
                    sheet.Cells["C4"].PutValue(35);

                    // Add a column chart
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
                    Chart chart = sheet.Charts[chartIndex];

                    // Set the data range for the chart
                    chart.NSeries.Add("B2:C4", true);
                    chart.NSeries.CategoryData = "A2:A4";

                    Console.WriteLine("Created a new workbook with a sample chart.");
                }

                // Ensure there is at least one chart in the first worksheet.
                Worksheet firstSheet = workbook.Worksheets[0];
                if (firstSheet.Charts.Count == 0)
                {
                    Console.WriteLine("No charts found in the workbook. Exiting.");
                    return;
                }

                Chart targetChart = firstSheet.Charts[0];

                // Apply a built‑in color palette that approximates the "Office" theme.
                try
                {
                    // The Office theme uses the default color palette; applying a monochromatic palette
                    // provides a consistent look across different environments.
                    targetChart.NSeries.ChangeColors(ChartColorPaletteType.MonochromaticPalette1);
                    Console.WriteLine("Chart color palette changed to approximate the built‑in \"Office\" theme.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to change chart colors: {ex.Message}");
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with updated chart theme to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Dispose the workbook if it implements IDisposable
                if (workbook is IDisposable disposableWorkbook)
                {
                    disposableWorkbook.Dispose();
                }
            }
        }
    }
}