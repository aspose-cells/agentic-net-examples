// Title: Enable OnePagePerSheet and export each Excel worksheet to an individual single‑page PDF with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set OnePagePerSheet option when saving to PDF | export each worksheet of an Excel file to a separate PDF file using Aspose.Cells | C# generate single‑page PDF per sheet from a workbook with Aspose.Cells | how to copy a worksheet to a new workbook before PDF conversion in Aspose.Cells | save Excel worksheets as individual PDF pages with PdfA1b compliance Aspose.Cells
// Tags: OnePagePerSheet PdfSaveOptions Aspose.Cells | export worksheet to single-page PDF C# | split Excel workbook into separate PDF files Aspose | copy worksheet to temporary workbook before PDF export | PdfA1b compliance setting Aspose.Cells | save each sheet as individual PDF Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace OnePagePerSheetPdfDemo
{
    // The example loads an Excel workbook, configures PdfSaveOptions with OnePagePerSheet enabled (and optional PdfA1b compliance), iterates through all worksheets, copies each sheet into a temporary workbook, and saves each sheet as a separate single‑page PDF file in a designated output folder.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: OnePagePerSheetPdfDemo <input_excel_file_path> [output_folder]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            // Determine output folder
            string outputFolder = args.Length > 1
                ? args[1]
                : Path.Combine(Path.GetDirectoryName(inputPath) ?? string.Empty, "PdfPages");

            try
            {
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Unable to create output folder \"{outputFolder}\". {ex.Message}");
                return;
            }

            try
            {
                // Load the source workbook
                Workbook sourceWorkbook = new Workbook(inputPath);
                int sheetCount = sourceWorkbook.Worksheets.Count;

                // Common PDF save options (OnePagePerSheet = true)
                PdfSaveOptions commonPdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    Compliance = PdfCompliance.PdfA1b // optional
                };

                Console.WriteLine($"Workbook loaded. Contains {sheetCount} worksheet(s).");

                // Process each worksheet individually
                for (int i = 0; i < sheetCount; i++)
                {
                    try
                    {
                        // Create a temporary workbook containing only the current sheet
                        Workbook singleSheetWb = new Workbook();
                        singleSheetWb.Worksheets.Clear();

                        // Copy the sheet by name (compatible with all Aspose.Cells versions)
                        string sheetName = sourceWorkbook.Worksheets[i].Name;
                        singleSheetWb.Worksheets.AddCopy(sheetName);

                        // Prepare PDF save options for this sheet
                        PdfSaveOptions pdfOptions = new PdfSaveOptions
                        {
                            OnePagePerSheet = commonPdfOptions.OnePagePerSheet,
                            Compliance = commonPdfOptions.Compliance
                        };

                        // Build a safe file name for the sheet
                        string safeSheetName = string.Concat(sheetName.Split(Path.GetInvalidFileNameChars()));
                        string outputPath = Path.Combine(outputFolder, $"{safeSheetName}.pdf");

                        // Save the single-sheet workbook as PDF using the options
                        singleSheetWb.Save(outputPath, pdfOptions);
                        Console.WriteLine($"Saved sheet \"{sheetName}\" to \"{outputPath}\" (single PDF page).");
                    }
                    catch (Exception exSheet)
                    {
                        Console.WriteLine($"Failed to save sheet index {i}: {exSheet.Message}");
                    }
                }

                Console.WriteLine("All sheets have been processed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
