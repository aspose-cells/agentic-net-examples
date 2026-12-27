using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace MergeWorksheetsToPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expect at least two arguments: output PDF path followed by one or more Excel file paths
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: MergeWorksheetsToPdf <output.pdf> <input1.xlsx> [<input2.xlsx> ...]");
                return;
            }

            string outputPdfPath = args[0];
            string[] inputFiles = new string[args.Length - 1];
            Array.Copy(args, 1, inputFiles, 0, inputFiles.Length);

            // Validate input files
            List<string> validFiles = new List<string>();
            foreach (var file in inputFiles)
            {
                if (!File.Exists(file))
                {
                    Console.WriteLine($"Error: File not found - {file}");
                }
                else
                {
                    validFiles.Add(Path.GetFullPath(file));
                }
            }

            if (validFiles.Count == 0)
            {
                Console.WriteLine("No valid input Excel files were provided. Exiting.");
                return;
            }

            try
            {
                // Create an empty workbook that will hold all merged worksheets
                Workbook mergedWorkbook = new Workbook();

                // Remove the default empty sheet that comes with a new workbook
                if (mergedWorkbook.Worksheets.Count > 0)
                {
                    mergedWorkbook.Worksheets.Clear();
                }

                // Process each input workbook in the order supplied
                foreach (var excelPath in validFiles)
                {
                    try
                    {
                        Console.WriteLine($"Loading workbook: {excelPath}");
                        Workbook srcWorkbook = new Workbook(excelPath);

                        // Copy each worksheet preserving its order
                        foreach (Worksheet srcSheet in srcWorkbook.Worksheets)
                        {
                            // Add a copy of the source sheet to the merged workbook (by name)
                            mergedWorkbook.Worksheets.AddCopy(srcSheet.Name);
                            Console.WriteLine($"  Copied sheet: {srcSheet.Name}");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to process '{excelPath}': {ex.Message}");
                    }
                }

                // Verify that we have at least one sheet to export
                if (mergedWorkbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("The merged workbook contains no worksheets. Nothing to export.");
                    return;
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Set PDF save options – one page per sheet
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                };

                // Save the merged workbook as a PDF
                Console.WriteLine($"Saving merged PDF to: {outputPdfPath}");
                mergedWorkbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine("PDF generation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}