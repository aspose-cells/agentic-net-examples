using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.LowCode;
using Aspose.Cells.Rendering;

namespace TsvToPdfConverter
{
    class Program
    {
        /// <summary>
        /// Converts a TSV (Tab‑Separated Values) file to a PDF document applying custom page margins.
        /// </summary>
        /// <param name="args">
        /// args[0] – Path to the source TSV file (required)
        /// args[1] – Path to the destination PDF file (required)
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: TsvToPdfConverter <input.tsv> <output.pdf>");
                return;
            }

            string tsvPath = args[0];
            string pdfPath = args[1];

            if (!File.Exists(tsvPath))
            {
                Console.WriteLine($"Error: TSV file not found at '{tsvPath}'.");
                return;
            }

            // Create a temporary XLSX file that will hold the workbook representation of the TSV.
            string tempXlsxPath = Path.Combine(Path.GetDirectoryName(pdfPath) ?? Environment.CurrentDirectory,
                                              $"temp_{Guid.NewGuid():N}.xlsx");

            try
            {
                // 1. Convert TSV to XLSX using the low‑code TextConverter.
                // The TextConverter works with CSV by default; TSV is also supported because it treats any delimiter.
                // We first copy the TSV to a CSV‑like file with tab delimiter preserved.
                TextConverter.Process(tsvPath, tempXlsxPath);
                Console.WriteLine($"TSV successfully converted to temporary XLSX: {tempXlsxPath}");

                // 2. Load the generated workbook.
                Workbook workbook = new Workbook(tempXlsxPath);

                // 3. Apply custom page margins (in inches). Adjust as needed.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    PageSetup ps = sheet.PageSetup;
                    ps.LeftMargin = 0.5;   // 0.5 inch left margin
                    ps.RightMargin = 0.5;  // 0.5 inch right margin
                    ps.TopMargin = 0.75;   // 0.75 inch top margin
                    ps.BottomMargin = 0.75;// 0.75 inch bottom margin
                }

                // 4. Configure PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // One page per worksheet improves readability for small sheets.
                    OnePagePerSheet = true,
                    // Optional: set compliance, compression, etc.
                    Compliance = PdfCompliance.PdfA1b
                };

                // 5. Save the workbook as PDF.
                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine($"PDF generated successfully at '{pdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
            finally
            {
                // Clean up the temporary XLSX file.
                if (File.Exists(tempXlsxPath))
                {
                    try
                    {
                        File.Delete(tempXlsxPath);
                    }
                    catch
                    {
                        // If deletion fails, ignore – the file will remain as a harmless temporary artifact.
                    }
                }
            }
        }
    }
}