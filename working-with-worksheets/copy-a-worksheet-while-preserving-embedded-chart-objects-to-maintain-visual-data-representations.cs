using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

class Program
{
    static void Main(string[] args)
    {
        // Define input and output file names
        string inputFile = "InputWithChart.xlsx";
        string outputFile = "CopiedWorksheet.xlsx";

        try
        {
            // Ensure we have a workbook with at least one chart.
            // If the input file does not exist, create a sample workbook.
            if (!File.Exists(inputFile))
            {
                CreateSampleWorkbookWithChart(inputFile);
                Console.WriteLine($"Sample workbook created: {inputFile}");
            }

            // Load the workbook that contains the worksheet to be copied
            Workbook workbook = new Workbook(inputFile);
            Console.WriteLine($"Loaded workbook: {inputFile}");
            Console.WriteLine($"Original worksheet count: {workbook.Worksheets.Count}");

            // Get the first worksheet (index 0) as the source
            int sourceIndex = 0;
            Worksheet sourceSheet = workbook.Worksheets[sourceIndex];
            int sourceChartCount = sourceSheet.Charts.Count;
            Console.WriteLine($"Source worksheet \"{sourceSheet.Name}\" contains {sourceChartCount} chart(s).");

            // Copy the worksheet (preserves charts, shapes, formatting, etc.)
            int copiedIndex = workbook.Worksheets.AddCopy(sourceIndex);
            Worksheet copiedSheet = workbook.Worksheets[copiedIndex];
            copiedSheet.Name = sourceSheet.Name + "_Copy";

            int copiedChartCount = copiedSheet.Charts.Count;
            Console.WriteLine($"Copied worksheet \"{copiedSheet.Name}\" contains {copiedChartCount} chart(s).");

            // Verify that the chart objects are indeed present
            if (copiedChartCount == sourceChartCount && copiedChartCount > 0)
            {
                // Optionally, demonstrate accessing a chart in the copied sheet
                Chart copiedChart = copiedSheet.Charts[0];
                Console.WriteLine($"Copied chart name: {copiedChart.Name}");
                Console.WriteLine($"Copied chart type: {copiedChart.Type}");
                // Change a property to prove it's a separate object
                copiedChart.Title.Text = "Copied Chart Title";
            }

            // Save the workbook with the copied worksheet
            workbook.Save(outputFile);
            Console.WriteLine($"Workbook saved with copied worksheet: {outputFile}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }

    /// <summary>
    /// Creates a simple workbook containing data and an embedded chart.
    /// This method is used only when the expected input file does not exist.
    /// </summary>
    /// <param name="filePath">Path where the workbook will be saved.</param>
    private static void CreateSampleWorkbookWithChart(string filePath)
    {
        // Create a new workbook and get the default worksheet
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        ws.Name = "DataSheet";

        // Populate sample data
        ws.Cells["A1"].PutValue("Category");
        ws.Cells["B1"].PutValue("Value");
        ws.Cells["A2"].PutValue("Alpha");
        ws.Cells["A3"].PutValue("Beta");
        ws.Cells["A4"].PutValue("Gamma");
        ws.Cells["B2"].PutValue(30);
        ws.Cells["B3"].PutValue(45);
        ws.Cells["B4"].PutValue(25);

        // Add a column chart linked to the data range
        int chartIndex = ws.Charts.Add(ChartType.Column, 5, 0, 20, 10);
        Chart chart = ws.Charts[chartIndex];
        chart.NSeries.Add("B2:B4", true);
        chart.NSeries.CategoryData = "A2:A4";
        chart.Title.Text = "Sample Column Chart";

        // Optionally adjust the chart shape (size/position)
        ChartShape chartShape = chart.ChartObject;
        chartShape.Width = 500;
        chartShape.Height = 350;
        chartShape.X = 50;
        chartShape.Y = 50;

        // Save the workbook
        wb.Save(filePath);
    }
}