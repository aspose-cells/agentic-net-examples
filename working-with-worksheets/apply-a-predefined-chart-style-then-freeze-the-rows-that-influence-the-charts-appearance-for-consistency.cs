using System;
using Aspose.Cells;
using Aspose.Cells.Charts;   // Required for Chart and ChartType enums

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // Populate sample data for the chart (A1:B6)
            // Header row
            sheet.Cells["A1"].PutValue("Month");
            sheet.Cells["B1"].PutValue("Sales");

            // Data rows
            string[] months = { "Jan", "Feb", "Mar", "Apr", "May" };
            double[] sales = { 1200, 1500, 1800, 1300, 1700 };

            for (int i = 0; i < months.Length; i++)
            {
                sheet.Cells[i + 1, 0].PutValue(months[i]);   // Column A
                sheet.Cells[i + 1, 1].PutValue(sales[i]);   // Column B
            }

            // Add a column chart that uses the data range
            int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data series and category (X) axis data
            chart.NSeries.Add("B2:B6", true);
            chart.NSeries.CategoryData = "A2:A6";

            // Apply a predefined chart style (style index 1 corresponds to the first built‑in style)
            chart.Style = 1; // Use other indices (2, 3, ...) for different built‑in styles

            // Optional: give the chart a title
            chart.Title.Text = "Monthly Sales";

            // Freeze the rows that contain the data used by the chart (rows 1‑6)
            sheet.FreezePanes(6, 0, 6, 0);

            // Save the workbook to a file
            string outputPath = "ChartStyleFreezeRows.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}