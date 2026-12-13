// Title: How to fill worksheet cells with month, sales, and profit data and create a column chart using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# populate worksheet with monthly sales data for chart | Create column chart with multiple series from worksheet data using Aspose.Cells .NET | Set NSeries data range and category axis for a column chart in Aspose.Cells | Add chart title and move legend to bottom with Aspose.Cells C# example | Save workbook with chart to Excel file using Aspose.Cells for .NET
// Tags: populate worksheet cells Aspose.Cells | add column chart multiple series Aspose.Cells | define NSeries range Aspose.Cells | set category axis data Aspose.Cells | customize chart title legend Aspose.Cells | save workbook as Xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// Creates a new workbook, fills columns A‑C with month, sales, and profit values, adds a column chart, sets the series range to B2:C7, assigns the month column as category data, names the series, customizes the chart title and legend position, and saves the file as ChartDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate source data that will drive the chart
            // Header row
            worksheet.Cells["A1"].PutValue("Month");
            worksheet.Cells["B1"].PutValue("Sales");
            worksheet.Cells["C1"].PutValue("Profit");

            // Sample data rows
            string[] months = { "Jan", "Feb", "Mar", "Apr", "May", "Jun" };
            double[] sales = { 12000, 15000, 13000, 17000, 16000, 18000 };
            double[] profit = { 3000, 4000, 3500, 4500, 4200, 5000 };

            for (int i = 0; i < months.Length; i++)
            {
                int row = i + 2; // Data starts at row 2
                worksheet.Cells[row, 0].PutValue(months[i]);   // Column A
                worksheet.Cells[row, 1].PutValue(sales[i]);   // Column B
                worksheet.Cells[row, 2].PutValue(profit[i]);  // Column C
            }

            // Add a column chart to the worksheet
            // Parameters: ChartType, topRow, leftColumn, bottomRow, rightColumn
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 8, 0, 25, 10);
            Chart chart = worksheet.Charts[chartIndex];

            // Set the data range for the chart (Sales and Profit series)
            // The range is vertical (columns) because each series is in its own column
            chart.NSeries.Add("B2:C7", true);

            // Set the category (X‑axis) data to the months column
            chart.NSeries.CategoryData = "A2:A7";

            // Assign names to the series
            chart.NSeries[0].Name = "Sales";
            chart.NSeries[1].Name = "Profit";

            // Customize chart title
            chart.Title.Text = "Monthly Sales and Profit";

            // Position the legend at the bottom
            chart.Legend.Position = LegendPositionType.Bottom;

            // Save the workbook to a file
            string outputPath = "ChartDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error: " + ex.Message);
        }
    }
}
