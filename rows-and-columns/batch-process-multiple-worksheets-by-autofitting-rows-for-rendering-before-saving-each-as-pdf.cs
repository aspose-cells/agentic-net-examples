// Title: Auto‑fit rows and export each worksheet to a separate PDF file using Aspose.Cells for .NET (batch processing)
// Common Searches: C# code to auto‑fit rows in every sheet of an Excel workbook before converting each sheet to PDF with Aspose.Cells | How to batch export Excel worksheets to individual PDF files while adjusting row heights in Aspose.Cells .NET | Saving a single worksheet as PDF using PdfSaveOptions SheetSet in Aspose.Cells C# | Make worksheet names safe for file system when generating PDFs from Excel with Aspose.Cells | Command‑line tool for processing multiple worksheets and creating PDFs with auto‑fitted rows in .NET
// Tags: auto‑fit rows Aspose.Cells C# | export worksheet to PDF Aspose.Cells | PdfSaveOptions SheetSet usage | batch Excel to PDF conversion .NET | sanitize worksheet name for file path C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace BatchWorksheetPdfExport
{
    // A console application that accepts an Excel file path, creates an output folder, and iterates through all worksheets. For each sheet it determines the last data row, auto‑fits rows using AutoFitterOptions, sanitizes the sheet name for a valid file name, configures PdfSaveOptions with a SheetSet targeting the current sheet, and saves the sheet as an individual PDF. Errors are caught per worksheet, and progress is logged to the console.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: BatchWorksheetPdfExport <inputWorkbookPath> [outputDirectory]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Determine output directory
            string outputDir = args.Length > 1
                ? args[1]
                : Path.Combine(Path.GetDirectoryName(inputPath) ?? ".", "PdfOutputs");

            try
            {
                Directory.CreateDirectory(outputDir);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating output directory \"{outputDir}\": {ex.Message}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate over each worksheet
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    Console.WriteLine($"Processing worksheet \"{sheet.Name}\" (index {i})...");

                    try
                    {
                        // Auto‑fit all rows that contain data
                        int maxDataRow = sheet.Cells.MaxDataRow; // zero‑based index of the last row with data
                        if (maxDataRow >= 0)
                        {
                            // AutoFitRows(startRow, totalRows, options)
                            var fitOptions = new AutoFitterOptions { OnlyAuto = true };
                            sheet.AutoFitRows(0, maxDataRow + 1, fitOptions);
                            Console.WriteLine($"  Auto‑fitted rows 0..{maxDataRow}");
                        }
                        else
                        {
                            Console.WriteLine("  Worksheet is empty – skipping AutoFitRows.");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  Error during AutoFitRows: {ex.Message}");
                    }

                    // Prepare PDF save options for the current sheet only
                    var pdfOptions = new PdfSaveOptions
                    {
                        SheetSet = new SheetSet(new int[] { i })
                    };

                    // Build output file name
                    string safeSheetName = MakeFileSystemSafe(sheet.Name);
                    string outputPath = Path.Combine(outputDir, $"{safeSheetName}.pdf");

                    try
                    {
                        // Save the single sheet as PDF
                        workbook.Save(outputPath, pdfOptions);
                        Console.WriteLine($"  Saved PDF to \"{outputPath}\"");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  Error saving PDF: {ex.Message}");
                    }
                }

                Console.WriteLine("Batch processing completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static string MakeFileSystemSafe(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}
