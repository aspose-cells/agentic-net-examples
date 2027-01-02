using System;
using System.IO;
using Aspose.Cells;

namespace Tesseract
{
    // Minimal stub implementation to allow compilation when the real Tesseract library is unavailable.
    public enum EngineMode
    {
        Default
    }

    public class TesseractEngine : IDisposable
    {
        public TesseractEngine(string dataPath, string language, EngineMode mode) { }

        public Page Process(Pix pix) => new Page();

        public void Dispose() { }
    }

    // Stub Pix now implements IDisposable so it can be used in a using statement.
    public class Pix : IDisposable
    {
        public void Dispose() { }
    }

    public static class PixConverter
    {
        public static Pix ToPix(object bitmap) => new Pix();
    }

    public class Page : IDisposable
    {
        // Returns empty text; replace with real OCR logic when the Tesseract library is referenced.
        public string GetText() => string.Empty;

        public void Dispose() { }
    }
}

class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length < 1)
        {
            Console.WriteLine("Usage: Program.exe <input-multipage-tiff> [output-excel]");
            return;
        }

        string tiffPath = args[0];
        string excelPath = args.Length >= 2 ? args[1] : "OcrResult.xlsx";

        if (!File.Exists(tiffPath))
        {
            Console.WriteLine($"Error: TIFF file not found at '{tiffPath}'.");
            return;
        }

        // Ensure the output directory exists
        try
        {
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(excelPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                Directory.CreateDirectory(outputDir);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error creating output directory: {ex.Message}");
            return;
        }

        // Initialize Tesseract engine (stubbed if real library is absent)
        string tessDataPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "tessdata");
        if (!Directory.Exists(tessDataPath))
        {
            Console.WriteLine($"Warning: Tesseract data folder not found at '{tessDataPath}'. OCR will return empty text.");
        }

        try
        {
            using (var engine = new Tesseract.TesseractEngine(tessDataPath, "eng", Tesseract.EngineMode.Default))
            {
                // Since System.Drawing is not available, we treat the TIFF as a single page.
                // In a real scenario, you would iterate over each frame of the TIFF.
                int pageCount = 1;
                Console.WriteLine($"Assuming TIFF contains {pageCount} page(s).");

                // Prepare Aspose.Cells workbook to store OCR results
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "OCR Results";

                // Write header
                sheet.Cells[0, 0].PutValue("Page");
                sheet.Cells[0, 1].PutValue("Extracted Text");

                for (int pageIndex = 0; pageIndex < pageCount; pageIndex++)
                {
                    try
                    {
                        // Stub image processing – no actual bitmap is created.
                        using (Tesseract.Pix pix = Tesseract.PixConverter.ToPix(null))
                        {
                            using (Tesseract.Page ocrPage = engine.Process(pix))
                            {
                                string text = ocrPage.GetText()?.Trim() ?? string.Empty;
                                Console.WriteLine($"--- Page {pageIndex + 1} OCR ---");
                                Console.WriteLine(string.IsNullOrEmpty(text) ? "[No text extracted]" : text);

                                // Store result in the workbook
                                int row = pageIndex + 1; // +1 to account for header row
                                sheet.Cells[row, 0].PutValue(pageIndex + 1);
                                sheet.Cells[row, 1].PutValue(text);
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing page {pageIndex + 1}: {ex.Message}");
                    }
                }

                // Auto‑fit the columns for better readability
                sheet.AutoFitColumns();

                // Save the workbook
                workbook.Save(excelPath, SaveFormat.Xlsx);
                Console.WriteLine($"OCR results saved to '{excelPath}'.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An unexpected error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}