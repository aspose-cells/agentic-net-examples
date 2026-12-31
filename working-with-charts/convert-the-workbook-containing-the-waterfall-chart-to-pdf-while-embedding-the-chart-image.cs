using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        // Paths – adjust as needed
        string inputPath = "WaterfallChart.xlsx";
        string outputPdfPath = "WaterfallChart.pdf";
        string chartImagePath = "WaterfallChart.png";

        // Verify the input workbook exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Locate the first Waterfall chart in the workbook
            Worksheet chartWorksheet = null;
            Chart waterfallChart = null;

            foreach (Worksheet ws in workbook.Worksheets)
            {
                foreach (Chart ch in ws.Charts)
                {
                    if (ch.Type == ChartType.Waterfall)
                    {
                        chartWorksheet = ws;
                        waterfallChart = ch;
                        break;
                    }
                }
                if (waterfallChart != null) break;
            }

            if (waterfallChart == null)
            {
                Console.WriteLine("No Waterfall chart found in the workbook.");
                return;
            }

            // ------------------------------------------------------------
            // OPTIONAL: Export the Waterfall chart to a PNG image.
            // ------------------------------------------------------------
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                // The default image format is PNG, so no need to set ImageFormat explicitly.
                OnePagePerSheet = true
            };

            try
            {
                using (MemoryStream imgStream = new MemoryStream())
                {
                    // Render only the chart to the stream
                    waterfallChart.ToImage(imgStream, imgOptions);
                    File.WriteAllBytes(chartImagePath, imgStream.ToArray());
                    Console.WriteLine($"Chart image saved to \"{chartImagePath}\".");
                }
            }
            catch (Exception imgEx)
            {
                Console.WriteLine($"Failed to export chart image: {imgEx.Message}");
            }

            // ------------------------------------------------------------
            // Convert the entire workbook (including the chart) to PDF.
            // ------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true,
                Compliance = PdfCompliance.PdfA1b
            };

            try
            {
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Workbook successfully converted to PDF: \"{outputPdfPath}\".");
            }
            catch (Exception pdfEx)
            {
                Console.WriteLine($"Failed to save PDF: {pdfEx.Message}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}