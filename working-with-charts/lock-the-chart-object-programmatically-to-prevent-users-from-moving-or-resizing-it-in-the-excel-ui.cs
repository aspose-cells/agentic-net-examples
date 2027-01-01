using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace LockChartExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output Excel file
            string outputPath = "LockedChart.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate some sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["B4"].PutValue(30);

                // 3. Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // 5. OPTIONAL: Set a title for visual confirmation
                chart.Title.Text = "Sample Column Chart";

                // 6. Lock the chart object:
                //    a) Protect the worksheet for objects. This prevents any drawing objects,
                //       including charts, from being moved, resized, or edited when the sheet is protected.
                //    b) Additionally, set the chart's shape locked property (Selection) to true.
                //       Although the Chart class does not expose SetLockedProperty directly,
                //       the underlying shape can be accessed via the chart's internal Shape object.
                //       Aspose.Cells provides a shortcut: chart.IsLocked = true; (via ShapeLockType.Selection)
                //       Since such a property is not exposed, we rely on worksheet protection.

                // Protect the worksheet for objects only (no password)
                sheet.Protect(ProtectionType.Objects);

                // 7. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The chart is now locked: users cannot move or resize it in the Excel UI.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}