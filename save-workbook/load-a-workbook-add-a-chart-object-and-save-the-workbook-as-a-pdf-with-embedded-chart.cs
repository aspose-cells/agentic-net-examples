using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace AsposeCellsChartToPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input workbook and output PDF
            string inputPath = "input.xlsx";
            string outputPdfPath = "output.pdf";

            try
            {
                Workbook workbook;

                // If the input file exists, load it; otherwise create a new workbook with sample data
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];

                    // Sample data for the chart
                    ws.Cells["A1"].PutValue("Category");
                    ws.Cells["B1"].PutValue("Value");
                    ws.Cells["A2"].PutValue("Apples");
                    ws.Cells["A3"].PutValue("Bananas");
                    ws.Cells["A4"].PutValue("Cherries");
                    ws.Cells["B2"].PutValue(120);
                    ws.Cells["B3"].PutValue(80);
                    ws.Cells["B4"].PutValue(150);
                }

                // Access the first worksheet (or create one if none)
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure there is data for the chart; if the worksheet is empty, add minimal data
                if (worksheet.Cells.MaxDataRow < 1 || worksheet.Cells.MaxDataColumn < 1)
                {
                    Console.WriteLine("Worksheet appears empty. Adding minimal data for the chart.");
                    worksheet.Cells["A1"].PutValue("Category");
                    worksheet.Cells["B1"].PutValue("Value");
                    worksheet.Cells["A2"].PutValue("Item1");
                    worksheet.Cells["B2"].PutValue(10);
                }

                // Add a chart (Column chart) to the worksheet
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // Define the data range for the chart
                // Assuming data starts at A1 with headers, values in column B
                // Adjust the range if your data layout differs
                string valueRange = "B2:B" + (worksheet.Cells.MaxDataRow + 1);
                string categoryRange = "A2:A" + (worksheet.Cells.MaxDataRow + 1);

                chart.NSeries.Add(valueRange, true);
                chart.NSeries.CategoryData = categoryRange;

                // Optional chart customizations
                chart.Title.Text = "Sample Data Chart";
                chart.ShowLegend = true;
                chart.Legend.Position = LegendPositionType.Bottom;

                // Save the workbook as PDF with the chart embedded
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // One page per sheet ensures the whole sheet (including the chart) fits on a single PDF page
                    OnePagePerSheet = true,
                    // You can set additional options here, e.g., compliance, image quality, etc.
                };

                Console.WriteLine($"Saving workbook as PDF to \"{outputPdfPath}\"...");
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine("PDF saved successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}