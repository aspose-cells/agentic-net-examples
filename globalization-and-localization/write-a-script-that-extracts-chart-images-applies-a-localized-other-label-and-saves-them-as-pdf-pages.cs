// Title: Extract Excel chart images, localize the "Other" label, and export each chart as a separate PDF page using Aspose.Cells for .NET
// Common Searches: how to export each chart from an Excel workbook to a separate PDF page using Aspose.Cells C# | replace pie chart "Other" slice label with localized text in Aspose.Cells | render an Excel chart to a PNG image with ImageOrPrintOptions in Aspose.Cells | add a chart image to a new worksheet and save the workbook as PDF with one page per sheet Aspose.Cells | set PDF/A compliance when saving a workbook to PDF with Aspose.Cells .NET
// Tags: chart image extraction to PNG Aspose.Cells | localize pie chart other label Aspose.Cells | insert picture into worksheet Aspose.Cells | save workbook as PDF one page per sheet Aspose.Cells | PDF/A compliance Aspose.Cells PDF export

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing; // for ImageType enum

// The program loads an Excel workbook, updates the last data point of each chart to a localized "Other" label, renders each chart to a high‑resolution PNG image, inserts the image into a new worksheet of a separate workbook, and saves that workbook as a PDF where each worksheet becomes an individual PDF page with optional PDF/A‑1b compliance.
class Program
{
    static void Main(string[] args)
    {
        // Input Excel file containing charts
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        // Output PDF file that will contain one page per chart
        string outputPdfPath = "charts.pdf";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the source workbook
            Workbook srcWorkbook = new Workbook(inputPath);

            // Create a new workbook that will hold the chart images
            Workbook pdfWorkbook = new Workbook();
            pdfWorkbook.Worksheets.Clear(); // Remove the default sheet

            // Iterate through all worksheets and their charts
            foreach (Worksheet srcSheet in srcWorkbook.Worksheets)
            {
                foreach (Chart chart in srcSheet.Charts)
                {
                    try
                    {
                        // -------------------------------------------------
                        // 1. Localize the "Other" label for Pie/Bar of Pie charts
                        // -------------------------------------------------
                        foreach (Series series in chart.NSeries)
                        {
                            if (series.Points.Count > 0)
                            {
                                ChartPoint otherPoint = series.Points[series.Points.Count - 1];
                                otherPoint.DataLabels.ShowValue = true;
                                otherPoint.DataLabels.ShowCategoryName = false;
                                otherPoint.DataLabels.ShowSeriesName = false;
                                otherPoint.DataLabels.Text = "Other"; // Replace with localized text if needed
                            }
                        }

                        // -------------------------------------------------
                        // 2. Render the chart to an image (PNG)
                        // -------------------------------------------------
                        using (MemoryStream chartImageStream = new MemoryStream())
                        {
                            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                            {
                                ImageType = ImageType.Png,          // Set image type to PNG
                                OnePagePerSheet = true,
                                HorizontalResolution = 300,
                                VerticalResolution = 300
                            };

                            // Render chart to the memory stream
                            chart.ToImage(chartImageStream, imgOptions);
                            chartImageStream.Position = 0; // Reset stream position for reading

                            // -------------------------------------------------
                            // 3. Insert the image into a new worksheet of the PDF workbook
                            // -------------------------------------------------
                            int sheetIndex = pdfWorkbook.Worksheets.Add();
                            Worksheet imgSheet = pdfWorkbook.Worksheets[sheetIndex];
                            imgSheet.Pictures.Add(0, 0, chartImageStream);
                        }
                    }
                    catch (Exception chartEx)
                    {
                        Console.WriteLine($"Warning: Failed to process chart \"{chart.Name}\": {chartEx.Message}");
                    }
                }
            }

            // -------------------------------------------------
            // 4. Save the workbook as a PDF with one page per sheet
            // -------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true,
                Compliance = PdfCompliance.PdfA1b // optional: set PDF/A compliance
            };

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPdfPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            pdfWorkbook.Save(outputPdfPath, pdfOptions);
            Console.WriteLine($"Successfully saved chart images to PDF: {outputPdfPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
