using System;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace WordArtPdfAsyncDemo
{
    class Program
    {
        static async Task Main(string[] args)
        {
            const string sourceExcelPath = "WordArtDemo.xlsx";
            const string outputPdfPath = "WordArtDemo.pdf";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if it exists; otherwise create a new one.
                if (File.Exists(sourceExcelPath))
                {
                    workbook = new Workbook(sourceExcelPath);
                    Console.WriteLine($"Loaded workbook from \"{sourceExcelPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "WordArtSheet";

                    // Add WordArt shapes with different preset styles.
                    sheet.Shapes.AddWordArt(
                        PresetWordArtStyle.WordArtStyle1,
                        "Aspose",
                        topRow: 1, top: 5,
                        leftColumn: 1, left: 5,
                        height: 60, width: 300);

                    sheet.Shapes.AddWordArt(
                        PresetWordArtStyle.WordArtStyle2,
                        "Cells",
                        topRow: 4, top: 5,
                        leftColumn: 1, left: 5,
                        height: 60, width: 300);

                    // Add a regular rectangle shape for contrast.
                    sheet.Shapes.AddRectangle(6, 5, 1, 5, 200, 80);

                    // Save the intermediate Excel file.
                    workbook.Save(sourceExcelPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Created workbook with WordArt and saved as \"{sourceExcelPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error loading or creating workbook: {ex.Message}");
                return;
            }

            // Configure PDF save options.
            var pdfOptions = new PdfSaveOptions
            {
                Compliance = PdfCompliance.PdfA1b,
                OnePagePerSheet = true
            };

            // Perform the conversion asynchronously.
            try
            {
                Console.WriteLine("Starting asynchronous PDF conversion...");

                await Task.Run(() =>
                {
                    // Save the workbook as PDF using the configured options.
                    workbook.Save(outputPdfPath, pdfOptions);
                });

                Console.WriteLine($"PDF conversion completed successfully. File saved to \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error during PDF conversion: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}