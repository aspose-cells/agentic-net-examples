using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.LowCode;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        // Paths for input TSV, temporary XLSX, and output PDF
        string tsvPath = "input.tsv";
        string tempXlsxPath = "temp.xlsx";
        string pdfPath = "output.pdf";

        // Verify the TSV file exists
        if (!File.Exists(tsvPath))
        {
            Console.WriteLine($"Error: TSV file not found at '{tsvPath}'.");
            return;
        }

        try
        {
            // 1. Convert TSV to XLSX using the low‑code TextConverter
            TextConverter.Process(tsvPath, tempXlsxPath);
            Console.WriteLine("TSV successfully converted to XLSX.");

            // 2. Load the generated workbook
            Workbook workbook = new Workbook(tempXlsxPath);
            Console.WriteLine("Workbook loaded from temporary XLSX.");

            // 3. Configure PDF save options:
            //    - OnePagePerSheet = true ensures each sheet occupies a single page.
            //    - AllColumnsInOnePagePerSheet = true forces all columns onto that page.
            //    - Compliance set to PDF/A‑1b (optional, can be omitted).
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true,
                AllColumnsInOnePagePerSheet = true,
                Compliance = PdfCompliance.PdfA1b
            };

            // 4. Save the workbook as PDF with the specified options
            workbook.Save(pdfPath, pdfOptions);
            Console.WriteLine($"PDF generated successfully at '{pdfPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
        finally
        {
            // Clean up the temporary XLSX file
            if (File.Exists(tempXlsxPath))
            {
                try
                {
                    File.Delete(tempXlsxPath);
                    Console.WriteLine("Temporary XLSX file deleted.");
                }
                catch (Exception cleanupEx)
                {
                    Console.WriteLine($"Failed to delete temporary file: {cleanupEx.Message}");
                }
            }
        }
    }
}