// Title: Convert an Excel workbook to PDF with fit‑to‑page scaling in C# using Aspose.Cells
// Common Searches: c# aspose.cells convert xlsx to pdf fit sheet to one page wide | set print area to used range and fit to printable area before PDF export aspose.cells | aspose.cells PdfSaveOptions OnePagePerSheet example c# | how to scale Excel worksheet to printable area when saving as PDF using Aspose.Cells | c# code to create sample workbook and export to pdf with page layout view aspose.cells
// Tags: Aspose.Cells PDFSaveOptions OnePagePerSheet | fit worksheet to printable area Aspose.Cells | set worksheet print area programmatically C# | export Excel workbook to PDF with page scaling | C# Aspose.Cells page layout view for PDF export | convert XLSX to PDF fit-to-page Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfConverter
{
    // The example loads an Excel workbook (or creates a sample one), sets each worksheet's print area to its used range, configures the page setup to fit the sheet to one page wide while allowing height to adjust, switches to Page Layout view, applies PdfSaveOptions with OnePagePerSheet enabled, and saves the workbook as a PDF.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine input and output paths
                string inputPath;
                string outputPath;

                if (args.Length >= 2)
                {
                    inputPath = args[0];
                    outputPath = args[1];
                }
                else
                {
                    // Use default file names in the executable directory
                    string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                    inputPath = Path.Combine(exeDir, "sample.xlsx");
                    outputPath = Path.Combine(exeDir, "sample_converted.pdf");
                }

                // Load existing workbook or create a sample one if missing
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }

                // Apply page scaling to fit the printable area for each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Use the used range as the print area
                    string usedRange = sheet.Cells.MaxDisplayRange.RefersTo;
                    sheet.PageSetup.PrintArea = usedRange;

                    // Fit the sheet to one page wide; height adjusts automatically
                    sheet.PageSetup.FitToPagesWide = 1;
                    sheet.PageSetup.FitToPagesTall = 0;

                    // Set worksheet view to Page Layout so scaling is respected
                    sheet.ViewType = ViewType.PageLayoutView;
                }

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                    // Compliance = PdfCompliance.PdfA1b   // optional
                };

                // Save the workbook as PDF
                Console.WriteLine($"Saving PDF to \"{outputPath}\"...");
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine("Conversion completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "DemoData";

            // Header
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["C1"].PutValue("Price");

            string[] products = { "Apple", "Banana", "Orange", "Grapes", "Mango" };
            Random rnd = new Random();

            // Data rows
            for (int i = 0; i < products.Length; i++)
            {
                int row = i + 2;
                ws.Cells[$"A{row}"].PutValue(products[i]);
                ws.Cells[$"B{row}"].PutValue(rnd.Next(1, 20));
                ws.Cells[$"C{row}"].PutValue(Math.Round(rnd.NextDouble() * 10, 2));
            }

            // Totals
            int totalRow = products.Length + 3;
            ws.Cells[$"A{totalRow}"].PutValue("Total");
            ws.Cells[$"B{totalRow}"].Formula = $"=SUM(B2:B{totalRow - 1})";
            ws.Cells[$"C{totalRow}"].Formula = $"=SUM(C2:C{totalRow - 1})";

            // Evaluate formulas
            wb.CalculateFormula();

            return wb;
        }
    }
}
