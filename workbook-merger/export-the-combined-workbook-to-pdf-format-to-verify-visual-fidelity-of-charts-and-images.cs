using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering; // Required for PdfCompliance enum

namespace ExportWorkbookToPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define the input Excel files that need to be combined.
            // Ensure these files exist in the same directory as the executable or provide full paths.
            string[] inputFiles = new string[]
            {
                "InputWorkbook1.xlsx",
                "InputWorkbook2.xlsx"
                // Add more file names here if needed.
            };

            // Define the output PDF file name.
            string outputPdfPath = "CombinedWorkbook.pdf";

            try
            {
                // Validate that at least one input file is provided.
                if (inputFiles.Length == 0)
                {
                    Console.WriteLine("No input files specified. Exiting.");
                    return;
                }

                // Verify the first file exists before loading.
                if (!File.Exists(inputFiles[0]))
                {
                    Console.WriteLine($"Error: The first input file \"{inputFiles[0]}\" does not exist.");
                    return;
                }

                // Load the first workbook which will become the combined workbook.
                Workbook combinedWorkbook = new Workbook(inputFiles[0]);

                // Copy worksheets from additional workbooks.
                for (int i = 1; i < inputFiles.Length; i++)
                {
                    string filePath = inputFiles[i];
                    if (!File.Exists(filePath))
                    {
                        Console.WriteLine($"Warning: File \"{filePath}\" does not exist and will be skipped.");
                        continue;
                    }

                    try
                    {
                        Workbook sourceWorkbook = new Workbook(filePath);
                        foreach (Worksheet srcSheet in sourceWorkbook.Worksheets)
                        {
                            // Copy by sheet name to avoid overload issues.
                            combinedWorkbook.Worksheets.AddCopy(srcSheet.Name);
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error loading \"{filePath}\": {ex.Message}");
                    }
                }

                // Recalculate all formulas.
                combinedWorkbook.CalculateFormula();

                // Prepare PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Compliance = PdfCompliance.PdfA1b, // Use PDF/A‑1b for archival fidelity.
                    OnePagePerSheet = false           // Keep original sheet layout.
                };

                // Save the combined workbook as a PDF.
                try
                {
                    combinedWorkbook.Save(outputPdfPath, pdfOptions);
                    Console.WriteLine($"Successfully exported combined workbook to PDF: {Path.GetFullPath(outputPdfPath)}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving PDF \"{outputPdfPath}\": {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                // Output detailed error information – do not hide failures.
                Console.WriteLine("An error occurred while exporting the workbook to PDF:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}