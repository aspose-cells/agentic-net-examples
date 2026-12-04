// Title: C# batch conversion of Excel workbooks to PDF with Aspose.Cells, error logging and continuation
// Common Searches: how to convert all Excel files in a folder to PDF using Aspose.Cells C# with robust error handling | Aspose.Cells C# batch convert .xls .xlsx .csv to PDF and record failed files | skip corrupted Excel workbooks during bulk PDF conversion with Aspose.Cells in .NET | C# program to recursively process Excel files, save as PDF and write conversion errors to a log | using PdfSaveOptions for PDF/A‑1b compliance in Aspose.Cells batch conversion
// Tags: Aspose.Cells batch Excel to PDF conversion | C# error handling workbook conversion | PdfSaveOptions PDF/A-1b compliance Aspose.Cells | log failed Excel conversions C# | recursive file processing Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace BatchConversion
{
    // The example validates input and output directories, recursively enumerates supported Excel files, and for each workbook loads it with Aspose.Cells, optionally calculates formulas, and saves it as a PDF using PdfSaveOptions (including PDF/A‑1b compliance and embedded fonts). Any exception while loading or saving is caught, logged to a conversion_errors.log file, and the loop continues, ending with a summary of successful and failed conversions.
    class Program
    {
        /// <param name="args">Command line arguments.</param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: BatchConversion.exe <inputFolder> <outputFolder>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            // Ensure output folder exists
            Directory.CreateDirectory(outputFolder);

            // Prepare log file for corrupted/failed files
            string logFilePath = Path.Combine(outputFolder, "conversion_errors.log");
            using (StreamWriter logWriter = new StreamWriter(logFilePath, append: true))
            {
                // Supported Excel extensions
                string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".csv", ".ods" };

                // Enumerate all files recursively
                string[] files = Directory.GetFiles(inputFolder, "*.*", SearchOption.AllDirectories);
                int successCount = 0;
                int failureCount = 0;

                foreach (string filePath in files)
                {
                    if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                    {
                        // Skip non‑Excel files
                        continue;
                    }

                    string relativePath = Path.GetRelativePath(inputFolder, filePath);
                    string outputPdfPath = Path.Combine(outputFolder,
                        Path.ChangeExtension(relativePath, ".pdf"));

                    try
                    {
                        // Ensure the directory for the output file exists
                        Directory.CreateDirectory(Path.GetDirectoryName(outputPdfPath));

                        // Load workbook (may throw if file is corrupted)
                        using (Workbook workbook = new Workbook(filePath))
                        {
                            // Optional: calculate all formulas before saving
                            workbook.CalculateFormula();

                            // Configure PDF save options (example: embed fonts, compliance)
                            PdfSaveOptions pdfOptions = new PdfSaveOptions
                            {
                                Compliance = PdfCompliance.PdfA1b,
                                OnePagePerSheet = false,
                                EmbedStandardWindowsFonts = true,
                                // You can add more options here as needed
                            };

                            // Save as PDF
                            workbook.Save(outputPdfPath, pdfOptions);
                        }

                        Console.WriteLine($"[SUCCESS] Converted: {relativePath} -> {Path.GetFileName(outputPdfPath)}");
                        successCount++;
                    }
                    catch (Exception ex)
                    {
                        // Log the error with file details and continue processing
                        string message = $"[ERROR] Failed to convert '{relativePath}'. Exception: {ex.Message}";
                        Console.WriteLine(message);
                        logWriter.WriteLine($"{DateTime.UtcNow:u} | {relativePath} | {ex.GetType().FullName} | {ex.Message}");
                        failureCount++;
                    }
                }

                // Summary
                Console.WriteLine();
                Console.WriteLine("Batch conversion completed.");
                Console.WriteLine($"Total files processed: {successCount + failureCount}");
                Console.WriteLine($"Successful conversions: {successCount}");
                Console.WriteLine($"Failed conversions: {failureCount}");
                Console.WriteLine($"Error details logged to: {logFilePath}");
            }
        }
    }
}
