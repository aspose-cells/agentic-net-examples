using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartNamedRangeDemo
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
                sheet.Name = "DataSheet";

                // Populate sample data
                // Column A – Category
                // Column B – Sales
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");
                sheet.Cells["A6"].PutValue("May");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["B5"].PutValue(130);
                sheet.Cells["B6"].PutValue(170);

                // Define a named range called SalesData that refers to the sales values (B2:B6)
                // The reference must include the sheet name.
                string namedRangeRef = $"{sheet.Name}!$B$2:$B$6";

                // Add the named range to the workbook's name collection
                int nameIndex = workbook.Worksheets.Names.Add("SalesData");
                Name salesName = workbook.Worksheets.Names[nameIndex];
                salesName.RefersTo = namedRangeRef;
                Console.WriteLine($"Named range 'SalesData' created with reference: {namedRangeRef}");

                // Add a column chart to the worksheet
                // Position the chart from row 8, column 0 to row 20, column 7
                int chartIndex = sheet.Charts.Add(ChartType.Column, 8, 0, 20, 7);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Monthly Sales";

                // Assign the named range as the chart data source
                // The second parameter (isVertical) indicates that the data series are plotted by column.
                chart.SetChartDataRange("SalesData", true);
                Console.WriteLine("Chart data range set to named range 'SalesData'.");

                // Optionally set the category (X‑axis) data to the categories in column A
                chart.NSeries.CategoryData = $"{sheet.Name}!$A$2:$A$6";

                // Save the workbook
                string outputPath = "ChartWithNamedRange.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any exception details
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}