// Title: Convert multiple XLSX workbooks to PDF/A‑1a in parallel with Aspose.Cells for C#
// Common Searches: C# parallel conversion of Excel files to PDF/A-1a using Aspose.Cells | How to batch process .xlsx to PDF/A-1a with Aspose.Cells in .NET | Aspose.Cells convert folder of XLSX to PDF/A-1a with multithreading | Save Excel workbook as PDF/A-1a with PdfSaveOptions in C# | Parallel.ForEach example for converting Excel to PDF/A with Aspose
// Tags: Aspose.Cells parallel XLSX to PDF/A conversion | PdfSaveOptions PDF/A-1a compliance C# | batch Excel to PDF/A conversion .NET | multithreaded workbook processing Aspose | generate PDF/A-1a from Excel files C#

using System;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace BatchXlsxToPdfA
{
    // The C# program scans a given directory for .xlsx files, creates an output folder, and uses Parallel.ForEach (matching the processor count) to load each workbook with Aspose.Cells, configure PdfSaveOptions for PDF/A‑1a compliance (including OnePagePerSheet and font embedding), and save each workbook as a PDF/A‑1a file. Successes and errors are logged to the console.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output directories.
            // If arguments are not supplied, use the current directory for input
            // and create a subfolder named "PdfA_Output" for the results.
            string inputDir = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();
            string outputDir = args.Length > 1 ? args[1] : Path.Combine(Directory.GetCurrentDirectory(), "PdfA_Output");

            if (!Directory.Exists(inputDir))
            {
                Console.Error.WriteLine($"Input directory does not exist: {inputDir}");
                return;
            }

            // Ensure the output directory exists.
            Directory.CreateDirectory(outputDir);

            // Get all .xlsx files (non-recursive; modify SearchOption if needed).
            string[] xlsxFiles = Directory.GetFiles(inputDir, "*.xlsx", SearchOption.TopDirectoryOnly);

            if (xlsxFiles.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in {inputDir}");
                return;
            }

            Console.WriteLine($"Found {xlsxFiles.Length} .xlsx file(s). Converting to PDF/A‑1a...");

            // Parallel processing: each file is handled independently.
            ParallelOptions parallelOptions = new ParallelOptions
            {
                // Adjust the degree of parallelism as needed.
                // By default it uses as many threads as there are processors.
                MaxDegreeOfParallelism = Environment.ProcessorCount
            };

            Parallel.ForEach(xlsxFiles, parallelOptions, xlsxPath =>
            {
                try
                {
                    // Load the workbook.
                    Workbook workbook = new Workbook(xlsxPath);

                    // Configure PDF save options for PDF/A‑1a compliance.
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        // PDF/A‑1a compliance.
                        Compliance = PdfCompliance.PdfA1a,

                        // Optional: one page per sheet improves predictability.
                        OnePagePerSheet = true,

                        // Ensure fonts are embedded (required for PDF/A).
                        EmbedStandardWindowsFonts = true
                    };

                    // Build output file name.
                    string fileNameWithoutExt = Path.GetFileNameWithoutExtension(xlsxPath);
                    string pdfPath = Path.Combine(outputDir, fileNameWithoutExt + ".pdf");

                    // Save the workbook as PDF/A‑1a.
                    workbook.Save(pdfPath, pdfOptions);

                    Console.WriteLine($"[SUCCESS] {Path.GetFileName(xlsxPath)} → {Path.GetFileName(pdfPath)}");
                }
                catch (Exception ex)
                {
                    // Log the error but continue processing other files.
                    Console.Error.WriteLine($"[ERROR] Failed to convert '{Path.GetFileName(xlsxPath)}': {ex.Message}");
                }
            });

            Console.WriteLine("Conversion process completed.");
        }
    }
}
