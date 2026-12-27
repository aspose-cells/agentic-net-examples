using System;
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
            Worksheet worksheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // Populate the range A1:B12 with sample data
            // ------------------------------------------------------------
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["B1"].PutValue("Value");

            for (int row = 2; row <= 12; row++)
            {
                // Category names: Item1, Item2, ...
                worksheet.Cells[$"A{row}"].PutValue($"Item{row - 1}");

                // Sample numeric values (you can change the logic as needed)
                worksheet.Cells[$"B{row}"].PutValue(row * 5);
            }

            // ------------------------------------------------------------
            // Add a chart to the worksheet
            // ------------------------------------------------------------
            // Parameters: chart type, top row, left column, bottom row, right column
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 14, 0, 30, 10);
            Chart chart = worksheet.Charts[chartIndex];

            // ------------------------------------------------------------
            // Bind the chart to the data range A1:B12
            // ------------------------------------------------------------
            // The second argument (isVertical) indicates that series are plotted
            // column‑by‑column (true) or row‑by‑row (false). For this simple two‑column
            // layout we use true (vertical).
            chart.SetChartDataRange("A1:B12", true);

            // Optionally set the category (X‑axis) data explicitly.
            // This is not required when SetChartDataRange is used, but it clarifies the intent.
            chart.NSeries.CategoryData = "A2:A12";

            // ------------------------------------------------------------
            // Save the workbook
            // ------------------------------------------------------------
            string outputPath = "ChartDataRangeDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Any exception will be written to the console – no failures are hidden.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}