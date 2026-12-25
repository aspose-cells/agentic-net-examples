using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartDataSourceAndFreeze
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Get the first worksheet and name it
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate sample data (rows 1‑5)
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["A5"].PutValue("Apr");
                sheet.Cells["B5"].PutValue(200);

                // Add a column chart positioned below the data
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 8);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Quarterly Sales";

                // Set the chart's data source (values) and category (X‑axis) labels
                chart.NSeries.Add("=Sheet1!$B$2:$B$5", true);
                chart.NSeries.CategoryData = "=Sheet1!$A$2:$A$5";

                // Freeze rows 1‑5 (zero‑based row index 5 corresponds to row 6)
                // Parameters: row, column, freezedRows, freezedColumns
                sheet.FreezePanes(5, 0, 5, 0);

                // Save the workbook
                string outFile = "ChartWithFrozenSource.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred: " + ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}