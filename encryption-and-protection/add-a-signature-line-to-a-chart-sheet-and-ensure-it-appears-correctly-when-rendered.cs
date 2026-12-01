// Title: Insert a signature line into an Excel chart sheet and export the chart as PNG with Aspose.Cells for .NET
// Common Searches: asp.net add signature line to chart sheet using Aspose.Cells C# | export Excel chart that contains a signature line to PNG with Aspose.Cells | check if a picture on a worksheet has a SignatureLine object in Aspose.Cells | create picture placeholder for signature line on worksheet in Aspose.Cells C# | render chart to image after adding signature line placeholder Aspose.Cells
// Tags: add signature line to worksheet picture Aspose.Cells | render chart to png Aspose.Cells | verify signature line presence Aspose.Cells | chart sheet with signature line C# | signature line placeholder picture Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartSheetSignatureLineDemo
{
    // The example creates a new workbook, populates a data sheet, adds a column chart, inserts a picture placeholder, attaches a configured SignatureLine to the picture, saves the workbook, renders the chart to a PNG file, and iterates through the worksheet's picture collection to confirm the signature line is present.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add a data worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Populate sample data for the chart.
                dataSheet.Cells["A1"].PutValue("Category");
                dataSheet.Cells["B1"].PutValue("Value");
                dataSheet.Cells["A2"].PutValue("A");
                dataSheet.Cells["B2"].PutValue(10);
                dataSheet.Cells["A3"].PutValue("B");
                dataSheet.Cells["B3"].PutValue(20);
                dataSheet.Cells["A4"].PutValue("C");
                dataSheet.Cells["B4"].PutValue(30);

                // -----------------------------------------------------------------
                // 2. Add a chart to the worksheet.
                // -----------------------------------------------------------------
                int chartIdx = dataSheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = dataSheet.Charts[chartIdx];
                chart.SetChartDataRange("Data!A1:B4", true);

                // -----------------------------------------------------------------
                // 3. Add a signature line to the worksheet (as a picture placeholder).
                // -----------------------------------------------------------------
                // Add a picture placeholder (no image) where the signature line will appear.
                // Row and column indices are zero‑based.
                int pictureIdx = dataSheet.Pictures.Add(2, 2, string.Empty);
                Picture picture = dataSheet.Pictures[pictureIdx];

                // Create and configure the signature line.
                SignatureLine sigLine = new SignatureLine
                {
                    Signer = "John Doe",
                    Title = "Chief Analyst",
                    Email = "john.doe@example.com",
                    IsLine = true,
                    AllowComments = true,
                    ShowSignedDate = true,
                    Instructions = "Please sign here.",
                    SignatureLineType = SignatureType.Default,
                    Id = Guid.NewGuid(),
                    ProviderId = Guid.Empty // default provider id for SignatureType.Default
                };

                // Assign the signature line to the picture.
                picture.SignatureLine = sigLine;

                // Optionally, set picture size so the signature line is visible.
                picture.Width = 200;
                picture.Height = 50;

                // -----------------------------------------------------------------
                // 4. Save the workbook.
                // -----------------------------------------------------------------
                string workbookPath = "ChartSheetSignatureLine.xlsx";
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {workbookPath}");

                // -----------------------------------------------------------------
                // 5. Render the chart (including the signature line) to an image.
                // -----------------------------------------------------------------
                string imagePath = "ChartSheetSignatureLine.png";
                // Use the overload that saves directly to a file to avoid System.Drawing dependencies.
                chart.ToImage(imagePath, ImageType.Png);
                Console.WriteLine($"Chart rendered to image {imagePath}");

                // -----------------------------------------------------------------
                // 6. Verify that the signature line is present in the picture collection.
                // -----------------------------------------------------------------
                bool signatureFound = false;
                foreach (Picture pic in dataSheet.Pictures)
                {
                    if (pic.SignatureLine != null)
                    {
                        signatureFound = true;
                        Console.WriteLine("Signature line found on a picture in the worksheet.");
                        break;
                    }
                }

                if (!signatureFound)
                {
                    Console.WriteLine("Signature line was not found on the worksheet.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
