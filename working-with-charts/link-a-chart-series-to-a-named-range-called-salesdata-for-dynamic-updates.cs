using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartSeriesNamedRangeDemo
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
                Cells cells = sheet.Cells;

                // Populate sample data (Months in column A, Sales figures in column B)
                string[] months = { "Jan", "Feb", "Mar", "Apr", "May", "Jun" };
                double[] sales = { 1200, 1500, 1800, 1300, 1700, 1600 };

                for (int i = 0; i < months.Length; i++)
                {
                    cells[i + 1, 0].PutValue(months[i]);   // Column A (0‑indexed)
                    cells[i + 1, 1].PutValue(sales[i]);   // Column B
                }

                // Define a named range "SalesData" that refers to the sales values (B2:B7)
                int salesNameIdx = workbook.Worksheets.Names.Add("SalesData");
                Name salesName = workbook.Worksheets.Names[salesNameIdx];
                salesName.RefersTo = "=Sheet1!$B$2:$B$7";

                // Define a named range for categories (months)
                int monthNameIdx = workbook.Worksheets.Names.Add("MonthNames");
                Name monthName = workbook.Worksheets.Names[monthNameIdx];
                monthName.RefersTo = "=Sheet1!$A$2:$A$7";

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 10, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Monthly Sales";

                // Link the chart series to the named range "SalesData"
                chart.NSeries.Add("=SalesData", true);

                // Link category (X) axis to the month names named range
                // Use the NSeries collection's CategoryData property (not per Series)
                chart.NSeries.CategoryData = "=MonthNames";

                // Recalculate formulas (if any) and refresh the chart
                workbook.CalculateFormula();

                // Ensure the output directory exists
                string outputPath = "ChartWithNamedRange.xlsx";
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the initial workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as '{outputPath}'. Chart series linked to named range 'SalesData'.");

                // Demonstrate dynamic update: modify the sales data and refresh the chart
                Console.WriteLine("Updating sales data to demonstrate dynamic chart refresh...");
                // Change the sales for March (row 4, column B) from 1800 to 2500
                cells[3, 1].PutValue(2500);
                workbook.CalculateFormula();

                string updatedPath = "ChartWithNamedRange_Updated.xlsx";
                workbook.Save(updatedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Updated workbook saved as '{updatedPath}'. Chart reflects new sales data.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}