// Title: Convert a folder of Excel workbooks to PDF in parallel with Aspose.Cells for .NET
// Common Searches: C# example for converting every .xls* file in a folder to PDF using Aspose.Cells and Parallel.ForEach | How to use OnePagePerSheet when batch converting Excel workbooks to PDF with Aspose.Cells | Running a console application that loads an Aspose.Cells license and processes multiple Excel files concurrently | Best practice for high‑throughput Excel to PDF conversion in .NET with multithreading | Command line arguments for input and output directories in Aspose.Cells batch conversion script
// Tags: parallel Excel to PDF conversion Aspose.Cells | batch workbook conversion .NET | multithreaded Excel file processing C# | folder based Excel to PDF conversion | Aspose.Cells license loading console

using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace BatchExcelToPdf
{
    // The program scans a given input directory (recursively) for Excel files (.xls, .xlsx, .xlsm, .xlsb), optionally loads an Aspose.Cells license, and uses Parallel.ForEach with a degree of parallelism equal to the processor count to convert each workbook to PDF. It sets the workbook's FileName, applies PdfSaveOptions (OnePagePerSheet = true, PdfA1b compliance), saves the PDF to an output folder, and logs success or error messages.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output directories
            string inputDir = args.Length > 0 ? args[0] : Path.Combine(Directory.GetCurrentDirectory(), "Input");
            string outputDir = args.Length > 1 ? args[1] : Path.Combine(Directory.GetCurrentDirectory(), "Output");

            // Validate input directory
            if (!Directory.Exists(inputDir))
            {
                Console.Error.WriteLine($"Input directory does not exist: {inputDir}");
                return;
            }

            // Ensure output directory exists
            Directory.CreateDirectory(outputDir);

            // Optional: Load Aspose.Cells license if a license file is present
            LoadLicenseIfExists();

            // Supported Excel extensions
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb" };

            // Gather all Excel files recursively
            var excelFiles = Directory.EnumerateFiles(inputDir, "*.*", SearchOption.AllDirectories)
                                      .Where(f => extensions.Contains(Path.GetExtension(f), StringComparer.OrdinalIgnoreCase))
                                      .ToList();

            if (!excelFiles.Any())
            {
                Console.WriteLine("No Excel files found to process.");
                return;
            }

            Console.WriteLine($"Found {excelFiles.Count} Excel file(s). Starting conversion...");

            // Parallel conversion
            var parallelOptions = new ParallelOptions
            {
                MaxDegreeOfParallelism = Environment.ProcessorCount
            };

            Parallel.ForEach(excelFiles, parallelOptions, excelPath =>
            {
                try
                {
                    // Load workbook
                    var workbook = new Workbook(excelPath);
                    // Set FileName property for external references (if any)
                    workbook.FileName = excelPath;

                    // Prepare output PDF path
                    string pdfFileName = Path.GetFileNameWithoutExtension(excelPath) + ".pdf";
                    string pdfPath = Path.Combine(outputDir, pdfFileName);

                    // Configure PDF save options (example: one page per sheet)
                    var pdfOptions = new PdfSaveOptions
                    {
                        OnePagePerSheet = true,
                        Compliance = PdfCompliance.PdfA1b // optional compliance setting
                    };

                    // Save as PDF
                    workbook.Save(pdfPath, pdfOptions);

                    Console.WriteLine($"[SUCCESS] Converted: {excelPath} -> {pdfPath}");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"[ERROR] Failed to convert '{excelPath}'. Exception: {ex.Message}");
                }
            });

            Console.WriteLine("Batch conversion completed.");
        }

        private static void LoadLicenseIfExists()
        {
            try
            {
                string licensePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Aspose.Cells.lic");
                if (File.Exists(licensePath))
                {
                    var license = new License();
                    license.SetLicense(licensePath);
                    Console.WriteLine("Aspose.Cells license loaded successfully.");
                }
                else
                {
                    Console.WriteLine("License file not found. Running in evaluation mode.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to load Aspose.Cells license. Exception: {ex.Message}");
            }
        }
    }
}
