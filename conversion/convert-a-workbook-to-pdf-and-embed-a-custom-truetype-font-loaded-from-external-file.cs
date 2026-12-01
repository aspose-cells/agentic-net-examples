// Title: Convert an Excel workbook to PDF while embedding a custom TrueType font using Aspose.Cells for .NET
// Common Searches: aspnet cells convert xlsx to pdf with external ttf font embedded | c# load custom TrueType font for PDF export in Aspose.Cells | setfontfolder aspnet cells embed custom font in generated PDF | pdfsaveoptions embedstandardwindowsfonts true for excel to pdf conversion | how to ensure custom font appears in PDF generated from Excel using Aspose.Cells
// Tags: Aspose.Cells custom font registration | PdfSaveOptions embed fonts in PDF | FontConfigs SetFontFolder external fonts | Excel to PDF conversion with embedded TrueType font | C# Aspose.Cells PDF export with custom fonts

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace EmbedCustomFontPdf
{
    // The example loads an Excel workbook, registers the folder containing a TrueType font via FontConfigs.SetFontFolder, configures PdfSaveOptions (including EmbedStandardWindowsFonts) to embed the custom font, and saves the workbook as a PDF. A demo mode creates a sample workbook and validates the presence of the font file.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 0 - Path to the source Excel workbook (e.g., "input.xlsx")
            // 1 - Path to the TrueType font file to embed (e.g., "MyFont.ttf")
            // 2 - Path for the output PDF file (e.g., "output.pdf")
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: EmbedCustomFontPdf <excelPath> <ttfFontPath> <outputPdfPath>");
                Console.WriteLine("Running demo with sample data...");

                // Create a temporary workbook for demonstration
                string demoExcel = Path.Combine(Path.GetTempPath(), "DemoWorkbook.xlsx");
                try
                {
                    CreateDemoWorkbook(demoExcel);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Demo workbook creation failed: {ex.Message}");
                    return;
                }

                // Expect a font file named "CustomFont.ttf" in the same folder as the executable
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                string demoFont = Path.Combine(exeDir, "CustomFont.ttf");
                if (!File.Exists(demoFont))
                {
                    Console.WriteLine($"Demo font not found at {demoFont}");
                    Console.WriteLine("Please place a TrueType font file named 'CustomFont.ttf' next to the executable.");
                    return;
                }

                string demoPdf = Path.Combine(Path.GetTempPath(), "DemoOutput.pdf");
                try
                {
                    ConvertToPdfWithEmbeddedFont(demoExcel, demoFont, demoPdf);
                    Console.WriteLine($"Demo PDF created at: {demoPdf}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Demo conversion failed: {ex.Message}");
                }

                return;
            }

            string excelPath = args[0];
            string ttfPath = args[1];
            string outputPdfPath = args[2];

            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                return;
            }

            if (!File.Exists(ttfPath))
            {
                Console.WriteLine($"Error: TrueType font file not found at '{ttfPath}'.");
                return;
            }

            try
            {
                ConvertToPdfWithEmbeddedFont(excelPath, ttfPath, outputPdfPath);
                Console.WriteLine($"PDF successfully saved to '{outputPdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during conversion: {ex.Message}");
            }
        }

        /// <param name="excelPath">Path to the source .xlsx/.xls file.</param>
        /// <param name="ttfPath">Path to the TrueType (.ttf) font file to embed.</param>
        /// <param name="outputPdfPath">Desired output PDF file path.</param>
        private static void ConvertToPdfWithEmbeddedFont(string excelPath, string ttfPath, string outputPdfPath)
        {
            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(excelPath);

                // Register the folder containing the custom font
                string fontFolder = Path.GetDirectoryName(ttfPath);
                if (!string.IsNullOrEmpty(fontFolder) && Directory.Exists(fontFolder))
                {
                    // Load fonts from the folder (recursive search)
                    FontConfigs.SetFontFolder(fontFolder, true);
                }
                else
                {
                    Console.WriteLine($"Warning: Font folder '{fontFolder}' does not exist. Custom font may not be embedded.");
                }

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    // Ensure custom fonts are embedded
                    EmbedStandardWindowsFonts = true
                };

                // Save the workbook as PDF using the configured options
                workbook.Save(outputPdfPath, pdfOptions);
            }
            catch (Exception)
            {
                // Rethrow after logging to allow outer handler to display the message
                throw;
            }
        }

        /// <summary>
        /// Creates a simple demo workbook with a cell that uses the custom font name.
        /// </summary>
        /// <param name="filePath">Path where the demo workbook will be saved.</param>
        private static void CreateDemoWorkbook(string filePath)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Demo";

            // Set a cell value and apply a font name that matches the custom font we will embed
            Cell cell = ws.Cells["A1"];
            cell.PutValue("Text rendered with custom TrueType font");
            Style style = cell.GetStyle();
            style.Font.Name = "Custom Font"; // Must match the name used in the font file
            style.Font.Size = 14;
            cell.SetStyle(style);

            // Save the workbook
            wb.Save(filePath, SaveFormat.Xlsx);
        }
    }
}
