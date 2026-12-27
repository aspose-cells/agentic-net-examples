using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

class Program
{
    static void Main(string[] args)
    {
        // Input workbook path (optional). If not supplied or file not found, a sample workbook is created.
        string inputPath = args.Length > 0 ? args[0] : null;
        Workbook workbook;

        if (!string.IsNullOrEmpty(inputPath) && System.IO.File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from '{inputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }
        }
        else
        {
            // Create a sample workbook with data suitable for a column chart.
            workbook = new Workbook();
            Worksheet ws = workbook.Worksheets[0];

            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Value");
            ws.Cells["A2"].PutValue("A");
            ws.Cells["B2"].PutValue(8000);
            ws.Cells["A3"].PutValue("B");
            ws.Cells["B3"].PutValue(4000);
            ws.Cells["A4"].PutValue("C");
            ws.Cells["B4"].PutValue(-8000);

            Console.WriteLine("Created sample workbook with data.");
        }

        Worksheet worksheet = workbook.Worksheets[0];

        // Ensure there is at least one chart. Use existing if present, otherwise add a new one.
        Chart chart = null;
        if (worksheet.Charts.Count > 0)
        {
            chart = worksheet.Charts[0];
            Console.WriteLine("Using the first existing chart in the worksheet.");
        }
        else
        {
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            chart = worksheet.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";
            Console.WriteLine("Added a new column chart.");
        }

        // Calculate the chart to generate axis labels.
        try
        {
            chart.Calculate();
            Console.WriteLine("Chart.Calculate() completed successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Chart.Calculate() failed: {ex.Message}");
            return;
        }

        // Retrieve axis texts after calculation.
        try
        {
            string[] valueAxisLabels = chart.ValueAxis.GetAxisTexts();
            string[] categoryAxisLabels = chart.CategoryAxis.GetAxisTexts();

            Console.WriteLine("\nValue Axis Labels:");
            foreach (string label in valueAxisLabels)
                Console.WriteLine(label);

            Console.WriteLine("\nCategory Axis Labels:");
            foreach (string label in categoryAxisLabels)
                Console.WriteLine(label);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error retrieving axis texts: {ex.Message}");
        }

        // Save the workbook (optional). Output path can be supplied as second argument.
        string outputPath = args.Length > 1 ? args[1] : "output.xlsx";
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}