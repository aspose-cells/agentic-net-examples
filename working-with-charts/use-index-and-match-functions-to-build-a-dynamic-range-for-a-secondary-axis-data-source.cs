using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsDynamicRangeDemo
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
                sheet.Name = "Data";

                // Populate sample data
                // Column A: Category (e.g., months)
                // Column B: Primary values
                // Column C: Secondary values
                string[] categories = { "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct" };
                double[] primaryValues = { 120, 150, 130, 170, 160, 180, 200, 190, 210, 230 };
                double[] secondaryValues = { 30, 45, 40, 55, 50, 60, 70, 65, 75, 80 };

                // Write headers
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["C1"].PutValue("Profit");

                // Fill data rows
                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    sheet.Cells[row, 0].PutValue(categories[i]);          // Column A
                    sheet.Cells[row, 1].PutValue(primaryValues[i]);      // Column B
                    sheet.Cells[row, 2].PutValue(secondaryValues[i]);    // Column C
                }

                // Add a chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 12, 0, 30, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Sales vs Profit";

                // Primary series (Sales) – static range
                chart.NSeries.Add("=Data!$B$2:$B$11", true);
                chart.NSeries[0].Name = "Sales";

                // Build dynamic range for secondary series (Profit) using INDEX and MATCH
                // The formula creates a range that starts at the row where the first category matches
                // and ends at the row where the last category matches.
                string dynamicRangeFormula =
                    "=INDEX(Data!$C$2:$C$11, MATCH(Data!$A$2, Data!$A$2:$A$11, 0)):" +
                    "INDEX(Data!$C$2:$C$11, MATCH(Data!$A$11, Data!$A$2:$A$11, 0))";

                // Add secondary series using the dynamic range formula
                chart.NSeries.Add(dynamicRangeFormula, true);
                int secondarySeriesIndex = chart.NSeries.Count - 1;
                chart.NSeries[secondarySeriesIndex].Name = "Profit";

                // Optional: set chart type for secondary series to Line for better visual distinction
                chart.NSeries[secondarySeriesIndex].Type = ChartType.Line;

                // Save the workbook
                string outputPath = "DynamicRangeSecondaryAxis.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}