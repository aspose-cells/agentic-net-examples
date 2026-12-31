using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SalesData";

            // Populate header row
            sheet.Cells["A1"].PutValue("Month");
            sheet.Cells["B1"].PutValue("Product A");
            sheet.Cells["C1"].PutValue("Product B");
            sheet.Cells["D1"].PutValue("Product C");

            // Sample sales data
            string[] months = { "Jan", "Feb", "Mar", "Apr", "May", "Jun" };
            double[,] sales = {
                { 1200, 1500, 1100 },
                { 1300, 1600, 1150 },
                { 1250, 1550, 1200 },
                { 1400, 1700, 1300 },
                { 1500, 1800, 1350 },
                { 1600, 1900, 1400 }
            };

            // Fill the worksheet with the data
            for (int i = 0; i < months.Length; i++)
            {
                int row = i + 2; // Data starts at row 2 (A2)
                sheet.Cells[row, 0].PutValue(months[i]);          // Column A
                sheet.Cells[row, 1].PutValue(sales[i, 0]);       // Column B
                sheet.Cells[row, 2].PutValue(sales[i, 1]);       // Column C
                sheet.Cells[row, 3].PutValue(sales[i, 2]);       // Column D
            }

            // Add a column chart to visualize the sales data
            int chartIndex = sheet.Charts.Add(ChartType.Column, 8, 0, 25, 8);
            Chart chart = sheet.Charts[chartIndex];
            chart.Title.Text = "Monthly Sales";
            chart.NSeries.Add("B2:D7", true);          // Values for each product
            chart.NSeries.CategoryData = "A2:A7";      // Months as categories

            // Save the workbook to a file
            string outputPath = Path.Combine(Environment.CurrentDirectory, "SalesChart.xlsx");
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}