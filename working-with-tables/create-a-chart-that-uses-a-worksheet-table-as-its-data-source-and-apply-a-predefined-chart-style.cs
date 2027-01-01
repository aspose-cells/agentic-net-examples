using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Tables;

namespace AsposeCellsChartFromTable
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

                // Populate sample data (including headers)
                // A1: Category header, B1: Value header
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                // Fill some rows of data
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["A5"].PutValue("D");

                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);
                sheet.Cells["B5"].PutValue(40);

                // Define a table (ListObject) that covers the data range A1:B5
                // The table will have a name "SalesData"
                int tableIndex = sheet.ListObjects.Add("SalesData", "A1:B5", true);
                ListObject table = sheet.ListObjects[tableIndex];

                // Optional: Apply a built‑in table style (e.g., TableStyleMedium2)
                table.TableStyleType = TableStyleType.TableStyleMedium2;

                // Add a chart to the worksheet
                // Parameters: Chart type, top row, left column, bottom row, right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 22, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Use the table as the data source for the chart.
                // SetChartDataRange accepts a string address; we use the table's DataRange.RefersTo
                // which returns an address like "Sheet1!$A$1:$B$5".
                chart.SetChartDataRange(table.DataRange.RefersTo, true);

                // Apply a predefined chart style (built‑in style index 2)
                // Style values correspond to Excel's built‑in chart styles.
                chart.Style = 2;

                // Optional: Set a chart title for clarity
                chart.Title.Text = "Sales by Category";

                // Save the workbook to a file
                string outputPath = "ChartFromTable.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}