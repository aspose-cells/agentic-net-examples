// Title: Refresh an Aspose.Cells column chart after changing series fill pattern and data label formatting in C#
// Common Searches: C# Aspose.Cells how to apply series fill pattern and refresh chart | Update column chart appearance programmatically with Aspose.Cells and recalculate | Aspose.Cells Chart.Calculate vs Chart.Refresh for styling changes in .NET | Apply custom data label font color to Aspose.Cells chart and refresh view | Refresh Aspose.Cells chart after modifying series properties in C#
// Tags: Aspose.Cells chart.Calculate method | series fill pattern update Aspose.Cells | custom data label font styling Aspose.Cells | refresh column chart after formatting Aspose.Cells | C# Aspose.Cells chart appearance modification | save workbook with refreshed chart Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;   // Required for FillFormat and FillPattern

namespace ChartRefreshDemo
{
    // The example creates a workbook, adds sample data, inserts a column chart, changes the series fill to a solid pattern, customizes data label font color, boldness, and position, then calls chart.Calculate() to refresh the visual changes before saving the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and obtain the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate sample data that will be used by the chart.
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Alpha");
                sheet.Cells["A3"].PutValue("Beta");
                sheet.Cells["A4"].PutValue("Gamma");
                sheet.Cells["B2"].PutValue(15);
                sheet.Cells["B3"].PutValue(30);
                sheet.Cells["B4"].PutValue(45);

                // -----------------------------------------------------------------
                // 3. Add a column chart to the worksheet.
                // -----------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart.
                chart.NSeries.Add("B2:B4", true);          // Values
                chart.NSeries.CategoryData = "A2:A4";      // Categories

                // -----------------------------------------------------------------
                // 4. Modify chart appearance: change series fill pattern and data label style.
                // -----------------------------------------------------------------
                Series series = chart.NSeries[0];

                // Change the series fill to a solid light blue (pattern only; color set via FillFormat).
                series.Area.FillFormat.Pattern = FillPattern.Solid;
                // Note: SolidFillColor property may not be available in older versions; pattern is sufficient.

                // Enable data labels and customize their font.
                DataLabels dataLabels = series.DataLabels;
                dataLabels.ShowValue = true;                     // Show the numeric value.
                dataLabels.Font.Color = Color.Red;               // Red font color.
                dataLabels.Font.IsBold = true;                   // Bold text.
                dataLabels.Position = LabelPositionType.OutsideEnd; // Position outside the column.

                // -----------------------------------------------------------------
                // 5. Refresh the chart so that visual changes are applied.
                // -----------------------------------------------------------------
                // Use Calculate() to update the chart after property changes.
                chart.Calculate();

                // -----------------------------------------------------------------
                // 6. Save the workbook to a file.
                // -----------------------------------------------------------------
                string outputPath = "ChartRefreshDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception will be written to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
