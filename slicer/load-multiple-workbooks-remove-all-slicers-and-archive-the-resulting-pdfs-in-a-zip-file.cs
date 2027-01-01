// Title: C# program to remove all slicers from multiple Excel workbooks and bundle the generated PDFs into a zip using Aspose.Cells
// Common Searches: C# batch remove slicers from Excel files and export each workbook to PDF with Aspose.Cells | How to iterate through worksheets and delete slicer objects using Aspose.Cells .NET | Create a zip archive of PDFs generated from Excel workbooks after removing slicers in C# | Aspose.Cells remove slicer collection and save workbook as PDF in a loop | Automate PDF conversion of Excel workbooks without slicers using Aspose.Cells
// Tags: slicer collection removal Aspose.Cells | excel workbook to PDF conversion Aspose.Cells | batch Excel processing Aspose.Cells C# | zip archive creation .NET | slicer object cleanup Aspose.Cells

using System;
using System.IO;
using System.IO.Compression;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace RemoveSlicersAndArchivePdf
{
    // The utility scans a folder for Excel files (.xlsx, .xls, .xlsm), loads each workbook with Aspose.Cells, removes every slicer from all worksheets, saves the cleaned workbook as a PDF in a temporary location, and then compresses all PDFs into a single zip archive before cleaning up temporary files.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input folder and output zip path
            string inputFolder = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();
            string outputZipPath = args.Length > 1 ? args[1] : Path.Combine(Directory.GetCurrentDirectory(), "Result.zip");

            if (!Directory.Exists(inputFolder))
            {
                Console.Error.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            // Create a temporary directory to store intermediate PDFs
            string tempPdfDir = Path.Combine(Path.GetTempPath(), "AsposeCellsPdf_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempPdfDir);

            try
            {
                // Process each workbook file in the input folder (supports .xlsx, .xls, .xlsm)
                string[] workbookFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
                foreach (string workbookPath in workbookFiles)
                {
                    string ext = Path.GetExtension(workbookPath).ToLowerInvariant();
                    if (ext != ".xlsx" && ext != ".xls" && ext != ".xlsm")
                    {
                        // Skip non‑Excel files
                        continue;
                    }

                    Console.WriteLine($"Processing workbook: {workbookPath}");

                    // Load the workbook
                    Workbook workbook;
                    try
                    {
                        workbook = new Workbook(workbookPath);
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine($"Failed to load workbook '{workbookPath}': {ex.Message}");
                        continue;
                    }

                    // Remove all slicers from every worksheet
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        var slicerCollection = sheet.Slicers;
                        // Remove slicers in reverse order to avoid index shifting
                        for (int i = slicerCollection.Count - 1; i >= 0; i--)
                        {
                            try
                            {
                                slicerCollection.RemoveAt(i);
                            }
                            catch (Exception ex)
                            {
                                Console.Error.WriteLine($"Failed to remove slicer at index {i} in sheet '{sheet.Name}': {ex.Message}");
                            }
                        }
                    }

                    // Save the modified workbook as PDF
                    string pdfFileName = Path.GetFileNameWithoutExtension(workbookPath) + ".pdf";
                    string pdfFullPath = Path.Combine(tempPdfDir, pdfFileName);

                    try
                    {
                        // Use default PDF save options; can be customized if needed
                        PdfSaveOptions pdfOptions = new PdfSaveOptions();
                        // Ensure all sheets are included (default behavior)
                        pdfOptions.SheetSet = SheetSet.All;

                        workbook.Save(pdfFullPath, pdfOptions);
                        Console.WriteLine($"Saved PDF: {pdfFullPath}");
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine($"Failed to save PDF for '{workbookPath}': {ex.Message}");
                    }
                }

                // Create the zip archive containing all generated PDFs
                Console.WriteLine($"Creating zip archive: {outputZipPath}");
                try
                {
                    // If the zip already exists, delete it first
                    if (File.Exists(outputZipPath))
                    {
                        File.Delete(outputZipPath);
                    }

                    using (ZipArchive zip = ZipFile.Open(outputZipPath, ZipArchiveMode.Create))
                    {
                        foreach (string pdfPath in Directory.GetFiles(tempPdfDir, "*.pdf"))
                        {
                            string entryName = Path.GetFileName(pdfPath);
                            zip.CreateEntryFromFile(pdfPath, entryName, CompressionLevel.Optimal);
                            Console.WriteLine($"Added '{entryName}' to zip.");
                        }
                    }

                    Console.WriteLine("Zip archive created successfully.");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to create zip archive: {ex.Message}");
                }
            }
            finally
            {
                // Clean up temporary PDF files
                try
                {
                    if (Directory.Exists(tempPdfDir))
                    {
                        Directory.Delete(tempPdfDir, true);
                    }
                }
                catch (Exception cleanupEx)
                {
                    Console.Error.WriteLine($"Failed to clean temporary directory '{tempPdfDir}': {cleanupEx.Message}");
                }
            }
        }
    }
}
