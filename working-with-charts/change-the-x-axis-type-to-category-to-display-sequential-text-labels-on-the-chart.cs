// Title: Set the X‑axis to a Category (text) scale for a column chart using Aspose.Cells in C#
// Common Searches: Aspose.Cells C# change chart X axis to category scale | how to display month names as X axis labels in Aspose.Cells column chart | set AxisBetweenCategories property for column chart in Aspose.Cells .NET | configure CategoryAxis.CategoryType to CategoryScale in Aspose.Cells example | create column chart with text categories using Aspose.Cells C#
// Tags: Aspose.Cells CategoryAxis type setting C# | column chart X axis text categories Aspose.Cells | AxisBetweenCategories property Aspose.Cells | NSeries data range configuration Aspose.Cells | save workbook with chart Aspose.Cells Xlsx

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartAxisDemo
{
    // The sample creates a workbook, fills it with month names and sales values, adds a column chart, assigns the data ranges, sets the CategoryAxis to treat labels as plain text categories, enables AxisBetweenCategories so each label is a distinct category, and saves the result as ChartWithCategoryAxis.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path where the resulting workbook will be saved
                const string outputPath = "ChartWithCategoryAxis.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Populate sample data
                // ------------------------------------------------------------
                // Header row
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Sales");

                // Sample sequential text labels for the X (category) axis
                string[] months = { "Jan", "Feb", "Mar", "Apr", "May", "Jun" };
                double[] sales = { 1200, 1500, 1800, 1300, 1700, 1600 };

                for (int i = 0; i < months.Length; i++)
                {
                    // Row numbers start at 2 because row 1 holds the headers
                    int row = i + 2;
                    sheet.Cells[$"A{row}"].PutValue(months[i]);   // Category (X‑axis) label
                    sheet.Cells[$"B{row}"].PutValue(sales[i]);   // Value (Y‑axis) data
                }

                // ------------------------------------------------------------
                // 2. Add a chart to the worksheet
                // ------------------------------------------------------------
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 8, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Define the data range for the series (values) and the category axis (labels)
                chart.NSeries.Add("B2:B7", true);          // Values
                chart.NSeries.CategoryData = "A2:A7";      // Categories (X‑axis labels)

                // ------------------------------------------------------------
                // 3. Change the X axis (CategoryAxis) type to display sequential text labels
                // ------------------------------------------------------------
                // Use CategoryScale to treat labels as plain text categories
                chart.CategoryAxis.CategoryType = CategoryType.CategoryScale;

                // Ensure the axis treats each label as a distinct category (no date scaling)
                chart.CategoryAxis.AxisBetweenCategories = true;

                // ------------------------------------------------------------
                // 4. (Optional) Fine‑tune appearance
                // ------------------------------------------------------------
                chart.Title.Text = "Monthly Sales";
                chart.ValueAxis.Title.Text = "Sales (USD)";
                chart.CategoryAxis.Title.Text = "Month";

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("The chart's X axis is now set to Category (Text) type, displaying sequential labels.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
