// Title: C# example: Hide columns K‑M in an Excel workbook and generate a PDF using Aspose.Cells
// Common Searches: how to hide a range of columns in an Excel workbook with Aspose.Cells C# | export Excel to PDF while keeping hidden columns visible using Aspose.Cells .NET | Aspose.Cells C# hide columns K to M before saving as PDF | C# code to hide specific columns in all worksheets and create a PDF output | Aspose.Cells PdfSaveOptions to render hidden columns in the generated PDF
// Tags: Aspose.Cells hide column range K-M | PdfSaveOptions OnePagePerSheet Aspose.Cells | Excel to PDF conversion preserving hidden columns | C# hide specific columns Aspose.Cells | generate PDF from workbook with hidden columns Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HideColumnsAndExportPdf
{
    // The sample loads an XLSX file (or creates one), programmatically hides columns K through M in every worksheet, configures PdfSaveOptions (including OnePagePerSheet and PDF/A‑1b compliance), and saves the workbook as a PDF where the previously hidden columns are rendered in the output.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputPdf = "output.pdf";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a sample workbook
                if (File.Exists(inputFile))
                {
                    Console.WriteLine($"Loading workbook from \"{inputFile}\"...");
                    workbook = new Workbook(inputFile);
                }
                else
                {
                    Console.WriteLine($"File \"{inputFile}\" not found. Creating a sample workbook...");

                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleData";

                    // Populate some data across columns A to O (to see the effect of hiding K-M)
                    for (int row = 0; row < 10; row++)
                    {
                        for (int col = 0; col < 15; col++) // columns A (0) to O (14)
                        {
                            ws.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                        }
                    }

                    // Save the sample workbook so the user can inspect it if needed
                    workbook.Save(inputFile, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved as \"{inputFile}\".");
                }

                // Hide columns K (index 10) through M (index 12) in every worksheet
                Console.WriteLine("Hiding columns K through M (indexes 10‑12)...");
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    for (int colIndex = 10; colIndex <= 12; colIndex++)
                    {
                        sheet.Cells.HideColumn(colIndex);
                    }
                }

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    Compliance = PdfCompliance.PdfA1b // optional, demonstrates custom setting
                };

                // Save the workbook as PDF (hidden columns will be shown if the option is supported)
                Console.WriteLine($"Saving PDF to \"{outputPdf}\"...");
                workbook.Save(outputPdf, pdfOptions);

                Console.WriteLine("PDF generation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
