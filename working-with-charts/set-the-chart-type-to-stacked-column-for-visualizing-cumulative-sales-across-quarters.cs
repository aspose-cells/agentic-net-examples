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
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample sales data (Products vs Quarters)
            // Header row
            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Q1");
            sheet.Cells["C1"].PutValue("Q2");
            sheet.Cells["D1"].PutValue("Q3");
            sheet.Cells["E1"].PutValue("Q4");

            // Data rows
            sheet.Cells["A2"].PutValue("Product A");
            sheet.Cells["A3"].PutValue("Product B");
            sheet.Cells["A4"].PutValue("Product C");
            sheet.Cells["A5"].PutValue("Product D");

            // Sales figures (example values)
            sheet.Cells["B2"].PutValue(1200);
            sheet.Cells["C2"].PutValue(1500);
            sheet.Cells["D2"].PutValue(1800);
            sheet.Cells["E2"].PutValue(2000);

            sheet.Cells["B3"].PutValue(1000);
            sheet.Cells["C3"].PutValue(1300);
            sheet.Cells["D3"].PutValue(1600);
            sheet.Cells["E3"].PutValue(1900);

            sheet.Cells["B4"].PutValue(900);
            sheet.Cells["C4"].PutValue(1100);
            sheet.Cells["D4"].PutValue(1400);
            sheet.Cells["E4"].PutValue(1700);

            sheet.Cells["B5"].PutValue(800);
            sheet.Cells["C5"].PutValue(950);
            sheet.Cells["D5"].PutValue(1200);
            sheet.Cells["E5"].PutValue(1500);

            // Define chart placement (upper‑left and lower‑right cells)
            int chartUpperLeftRow = 7;
            int chartUpperLeftColumn = 0;
            int chartLowerRightRow = 25;
            int chartLowerRightColumn = 7;

            // Add a stacked column chart; Add returns the chart index
            int chartIndex = sheet.Charts.Add(ChartType.ColumnStacked,
                                              chartUpperLeftRow,
                                              chartUpperLeftColumn,
                                              chartLowerRightRow,
                                              chartLowerRightColumn);

            // Retrieve the Chart object using the index
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the series (sales values)
            // The second parameter (true) indicates that categories (products) are in rows
            chart.NSeries.Add("B2:E5", true);

            // Set the category (X‑axis) labels to the product names
            chart.NSeries.CategoryData = "A2:A5";

            // Optional: give the chart a title
            chart.Title.Text = "Cumulative Quarterly Sales (Stacked Column)";

            // Save the workbook
            string outputPath = "StackedColumnChart.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the stacked column chart:");
            Console.WriteLine(ex.Message);
        }
    }
}