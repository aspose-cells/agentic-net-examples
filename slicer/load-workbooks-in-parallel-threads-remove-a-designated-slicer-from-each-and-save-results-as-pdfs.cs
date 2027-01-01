// Title: Remove a Named Slicer from Multiple Excel Workbooks in Parallel and Save Each as PDF with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells delete slicer by name from workbook | process Excel files concurrently and export to PDF using Aspose.Cells | parallel removal of slicer from worksheets with Aspose.Cells .NET | batch convert Excel workbooks to PDF after removing specific slicer in C# | how to use Parallel.ForEach with Aspose.Cells to delete slicers and save PDFs
// Tags: remove slicer Aspose.Cells C# | parallel workbook processing Aspose.Cells | export workbook to PDF Aspose.Cells | batch Excel to PDF conversion C# | slicercollection removeat method Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Slicers;
using Aspose.Cells.Rendering;

namespace RemoveSlicerAndConvertToPdf
{
    // The console app validates input, scans a folder for Excel files, and uses Parallel.ForEach to load each workbook with Aspose.Cells. It searches all worksheets for a slicer matching the supplied name, removes it via the SlicerCollection, then saves the workbook as a PDF using PdfSaveOptions (PDF/A‑1b compliance). Errors are handled per file and progress is logged to the console.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: RemoveSlicerAndConvertToPdf <inputFolder> <slicerName> <outputFolder>");
                return;
            }

            string inputFolder = args[0];
            string slicerName = args[1];
            string outputFolder = args[2];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create output folder '{outputFolder}': {ex.Message}");
                    return;
                }
            }

            // Gather all supported workbook files
            string[] supportedExtensions = new[] { ".xlsx", ".xls", ".xlsb", ".xlsm", ".ods", ".csv" };
            List<string> workbookFiles = Directory.GetFiles(inputFolder)
                .Where(f => supportedExtensions.Contains(Path.GetExtension(f), StringComparer.OrdinalIgnoreCase))
                .ToList();

            if (workbookFiles.Count == 0)
            {
                Console.WriteLine("No workbook files found in the input folder.");
                return;
            }

            Console.WriteLine($"Found {workbookFiles.Count} workbook(s). Processing in parallel...");

            // Process each workbook in parallel
            ParallelOptions parallelOptions = new ParallelOptions
            {
                // Adjust degree of parallelism as needed; default uses Environment.ProcessorCount
                MaxDegreeOfParallelism = Environment.ProcessorCount
            };

            Parallel.ForEach(workbookFiles, parallelOptions, workbookPath =>
            {
                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(workbookPath);

                    // Iterate through all worksheets to find the slicer
                    bool slicerRemoved = false;
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        SlicerCollection slicers = sheet.Slicers;
                        // Find slicer by name (case‑insensitive)
                        for (int i = 0; i < slicers.Count; i++)
                        {
                            Slicer slicer = slicers[i];
                            if (string.Equals(slicer.Name, slicerName, StringComparison.OrdinalIgnoreCase))
                            {
                                // Remove the slicer
                                slicers.RemoveAt(i);
                                slicerRemoved = true;
                                Console.WriteLine($"[{Path.GetFileName(workbookPath)}] Removed slicer '{slicerName}' from sheet '{sheet.Name}'.");
                                // Break out of inner loop because collection has changed
                                break;
                            }
                        }

                        if (slicerRemoved)
                            break; // No need to continue scanning other sheets
                    }

                    if (!slicerRemoved)
                    {
                        Console.WriteLine($"[{Path.GetFileName(workbookPath)}] Slicer '{slicerName}' not found.");
                    }

                    // Prepare PDF save options (optional: you can configure security, compliance, etc.)
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        // Example: set compliance to PDF/A‑1b (remove if not required)
                        Compliance = PdfCompliance.PdfA1b,
                        OnePagePerSheet = false
                    };

                    // Determine output PDF path
                    string outputPdfPath = Path.Combine(outputFolder,
                        Path.GetFileNameWithoutExtension(workbookPath) + ".pdf");

                    // Save as PDF
                    workbook.Save(outputPdfPath, pdfOptions);
                    Console.WriteLine($"[{Path.GetFileName(workbookPath)}] Saved PDF to '{outputPdfPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing '{workbookPath}': {ex.Message}");
                }
            });

            Console.WriteLine("Processing completed.");
        }
    }
}
