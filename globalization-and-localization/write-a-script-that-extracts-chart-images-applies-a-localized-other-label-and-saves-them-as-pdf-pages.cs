// Title: C# example: extract Excel charts, localize the pie‑chart “Other” slice label, and save each chart as a separate PDF page using Aspose.Cells
// Common Searches: c# extract all charts from an Excel workbook and convert each to PDF with Aspose.Cells | how to change the label of the last slice in a pie chart using Aspose.Cells .NET | render an Excel chart to PNG and insert it into a new worksheet before PDF export in C# | Aspose.Cells generate separate PDF pages for each chart in a workbook | localize chart data labels for pie charts in Aspose.Cells C# example
// Tags: pie chart other slice localization Aspose.Cells | chart to PNG rendering Aspose.Cells | insert chart image into worksheet Aspose.Cells | one page per sheet PDF export Aspose.Cells | extract all charts from workbook Aspose.Cells | globalization of chart data labels Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace ChartImageToPdf
{
    // The program loads an Excel workbook, calculates formulas, iterates through every worksheet and chart, applies a localized "Other" label to the last data point of pie charts, renders each chart to a PNG image, inserts the image into a newly created worksheet of a separate workbook, and finally saves that workbook as a PDF with one page per sheet.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputPdf = "ChartsOutput.pdf";

            // Verify that the input file exists
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" not found.");
                return;
            }

            try
            {
                // Load the source workbook and calculate formulas
                Workbook srcWorkbook = new Workbook(inputFile);
                srcWorkbook.CalculateFormula();

                // Create a new workbook that will hold the chart images
                Workbook pdfWorkbook = new Workbook();
                pdfWorkbook.Worksheets.Clear();

                int chartPageIndex = 0;

                // Iterate through all worksheets and their charts
                foreach (Worksheet srcSheet in srcWorkbook.Worksheets)
                {
                    foreach (Chart chart in srcSheet.Charts)
                    {
                        try
                        {
                            // ----- Localize the "Other" label for pie‑type charts -----
                            // For Pie charts the last point can represent the "Other" slice
                            if (chart.Type == ChartType.Pie)
                            {
                                foreach (Series series in chart.NSeries)
                                {
                                    if (series.Points.Count > 0)
                                    {
                                        // The last point is the "Other" point
                                        ChartPoint otherPoint = series.Points[series.Points.Count - 1];

                                        // Apply the localized label
                                        otherPoint.DataLabels.Text = "Other";
                                        otherPoint.DataLabels.ShowValue = true;
                                    }
                                }
                            }

                            // ----- Render the chart to an image (PNG) -----
                            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                            {
                                ImageType = ImageType.Png
                            };

                            using (MemoryStream imgStream = new MemoryStream())
                            {
                                chart.ToImage(imgStream, imgOptions);
                                imgStream.Position = 0; // Reset for reading

                                // ----- Add a new worksheet to the PDF workbook and insert the image -----
                                Worksheet imgSheet = pdfWorkbook.Worksheets.Add($"Chart{chartPageIndex + 1}");
                                imgSheet.Pictures.Add(0, 0, imgStream);
                            }

                            chartPageIndex++;
                        }
                        catch (Exception chartEx)
                        {
                            Console.WriteLine($"Error processing chart on sheet \"{srcSheet.Name}\": {chartEx.Message}");
                        }
                    }
                }

                if (chartPageIndex == 0)
                {
                    Console.WriteLine("No charts were found in the input workbook.");
                    return;
                }

                // Save the workbook as PDF, one page per sheet
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                };

                pdfWorkbook.Save(outputPdf, pdfOptions);
                Console.WriteLine($"Successfully saved {chartPageIndex} chart(s) to \"{outputPdf}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
