using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

class Program
{
    static void Main(string[] args)
    {
        // Paths for input and output files
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Load an existing workbook if it exists; otherwise create a new one with sample data
        Workbook workbook;
        if (System.IO.File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from '{inputPath}'.");
            }
            catch (Exception loadEx)
            {
                Console.WriteLine($"Failed to load '{inputPath}': {loadEx.Message}");
                return;
            }
        }
        else
        {
            Console.WriteLine($"Input file '{inputPath}' not found. Creating a new workbook with sample data.");
            workbook = new Workbook();
            Worksheet ws = workbook.Worksheets[0];
            ws.Name = "Sheet1";

            // Sample data for the chart
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Value");
            ws.Cells["A2"].PutValue("A");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["A3"].PutValue("B");
            ws.Cells["B3"].PutValue(20);
            ws.Cells["A4"].PutValue("C");
            ws.Cells["B4"].PutValue(30);
        }

        try
        {
            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Add a column chart to the worksheet
            // Parameters: chart type, upper-left row, upper-left column, lower-right row, lower-right column
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = sheet.Charts[chartIndex];

            // Define the data range for the chart
            // Values series (B2:B4) – set isVertical = true to treat rows as categories
            chart.NSeries.Add("B2:B4", true);
            // Category (X‑axis) labels (A2:A4)
            chart.NSeries.CategoryData = "A2:A4";

            // Optional: set a chart title
            chart.Title.Text = "Sample Column Chart";

            // Save the workbook with the new chart
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred while adding the chart: {ex.Message}");
        }
    }
}