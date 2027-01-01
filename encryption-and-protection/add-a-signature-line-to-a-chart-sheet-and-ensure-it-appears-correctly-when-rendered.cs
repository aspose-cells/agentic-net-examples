using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace SignatureLineOnChartSheet
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Directory where result files will be saved
                string outputDir = Environment.CurrentDirectory;
                string workbookPath = Path.Combine(outputDir, "SignatureLineChartSheet.xlsx");
                string imagePath = Path.Combine(outputDir, "ChartSheetWithSignature.png");

                // 1. Create a new workbook (empty)
                Workbook workbook = new Workbook();

                // 2. Add a worksheet that will hold the source data for the chart
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Populate sample data
                dataSheet.Cells["A1"].PutValue("Category");
                dataSheet.Cells["B1"].PutValue("Value");
                dataSheet.Cells["A2"].PutValue("A");
                dataSheet.Cells["A3"].PutValue("B");
                dataSheet.Cells["A4"].PutValue("C");
                dataSheet.Cells["B2"].PutValue(10);
                dataSheet.Cells["B3"].PutValue(20);
                dataSheet.Cells["B4"].PutValue(30);

                // 3. Add a separate worksheet that will contain only the chart (acts as a chart sheet)
                Worksheet chartSheet = workbook.Worksheets.Add("SalesChart");

                // 4. Add a column chart to the chart sheet and bind it to the data range
                int chartIndex = chartSheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = chartSheet.Charts[chartIndex];
                chart.SetChartDataRange("Data!A1:B4", true);
                chart.Title.Text = "Sales by Category";

                // 5. Add a picture placeholder – this will host the signature line
                // Use an empty string instead of null to avoid nullable warnings
                int pictureIndex = chartSheet.Pictures.Add(0, 0, string.Empty);
                Picture signaturePicture = chartSheet.Pictures[pictureIndex];

                // 6. Create and configure the SignatureLine object
                SignatureLine sigLine = new SignatureLine
                {
                    Signer = "John Doe",
                    Title = "Sales Manager",
                    Email = "john.doe@example.com",
                    IsLine = true,
                    AllowComments = true,
                    ShowSignedDate = true,
                    Instructions = "Please sign here",
                    SignatureLineType = SignatureType.Default,
                    Id = Guid.NewGuid()
                };

                // 7. Attach the signature line to the picture shape
                signaturePicture.SignatureLine = sigLine;

                // Adjust picture size and position so the signature line is visible
                signaturePicture.Width = 200;
                signaturePicture.Height = 50;
                // Approximate positioning near bottom‑right of the sheet
                signaturePicture.Left = chartSheet.Cells.MaxColumn * 64 - 250;
                signaturePicture.Top = chartSheet.Cells.MaxRow * 20 - 80;

                // 8. Save the workbook
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {workbookPath}");

                // 9. Render the chart sheet to an image to verify the signature line appearance
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    OnePagePerSheet = true
                    // ImageFormat defaults to PNG
                };

                // Ensure the chart sheet is the active sheet for rendering
                workbook.Worksheets.ActiveSheetIndex = chartSheet.Index;

                // Use the chart sheet (Worksheet) for rendering
                SheetRender renderer = new SheetRender(chartSheet, imgOptions);
                // Render the first (and only) page of the active sheet (the chart sheet)
                renderer.ToImage(0, imagePath);
                Console.WriteLine($"Chart sheet rendered to image: {imagePath}");

                // 10. Output signature line properties for verification
                Console.WriteLine("Signature line properties:");
                Console.WriteLine($"  Signer: {sigLine.Signer}");
                Console.WriteLine($"  Title: {sigLine.Title}");
                Console.WriteLine($"  Email: {sigLine.Email}");
                Console.WriteLine($"  IsLine: {sigLine.IsLine}");
                Console.WriteLine($"  AllowComments: {sigLine.AllowComments}");
                Console.WriteLine($"  ShowSignedDate: {sigLine.ShowSignedDate}");
                Console.WriteLine($"  Instructions: {sigLine.Instructions}");
                Console.WriteLine($"  SignatureLineType: {sigLine.SignatureLineType}");
                Console.WriteLine($"  Id: {sigLine.Id}");

                Console.WriteLine("Process completed. Open the generated Excel file and the PNG image to verify the signature line.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}