using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

class Program
{
    static void Main(string[] args)
    {
        // Input Excel file containing the timeline data.
        // Expected format: Column A = Date (or any sequential label), Column B = Value.
        string inputFile = "input.xlsx";
        // Output PDF file that will contain the generated chart.
        string outputPdf = "timeline_chart.pdf";

        if (!File.Exists(inputFile))
        {
            Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputFile);
            Worksheet sheet = workbook.Worksheets[0];

            // Determine the range of data.
            // Assuming the first row (index 0) contains headers.
            int headerRow = 0;
            int firstDataRow = headerRow + 1; // row index where data starts
            int lastDataRow = sheet.Cells.MaxDataRow; // last row that contains data

            if (lastDataRow < firstDataRow)
            {
                Console.WriteLine("Error: No data rows found in the worksheet.");
                return;
            }

            // Create a line chart that will act as the timeline.
            // Position: rows 5‑20, columns 0‑8 (adjust as needed).
            int chartIndex = sheet.Charts.Add(ChartType.Line, 5, 0, 20, 8);
            Chart chart = sheet.Charts[chartIndex];
            chart.Title.Text = "Timeline Chart";

            // Remove any automatically added series.
            chart.NSeries.Clear();

            // Build the address strings for the series values and categories.
            // Example: "B2:B10" for values, "A2:A10" for categories.
            string valueRange = $"B{firstDataRow + 1}:B{lastDataRow + 1}";
            string categoryRange = $"A{firstDataRow + 1}:A{lastDataRow + 1}";

            // Add the series using the value range; set the category (X‑axis) data.
            chart.NSeries.Add(valueRange, true);
            chart.NSeries.CategoryData = categoryRange;

            // Optional: format the chart appearance.
            chart.PlotArea.Area.ForegroundColor = System.Drawing.Color.LightYellow;
            chart.PlotArea.Area.BackgroundColor = System.Drawing.Color.White;
            chart.Legend.Position = LegendPositionType.Bottom;

            // Save the workbook (including the chart) as a PDF.
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true,
                Compliance = PdfCompliance.PdfA1b
            };
            workbook.Save(outputPdf, pdfOptions);

            Console.WriteLine($"Success: Timeline chart exported to \"{outputPdf}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Exception occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}