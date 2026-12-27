using System;
using System.IO;
using Aspose.Cells;

namespace BatchWorkbookPdfExport
{
    class Program
    {
        /// <summary>
        /// Batch processes all Excel workbooks in a folder, sets the background image of the first worksheet
        /// from a shared image stream, and saves each workbook as a PDF file.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the folder containing source Excel files (e.g., *.xlsx).  
        /// args[1] - Path to the folder where PDF files will be written.  
        /// args[2] - Path to the image file that will be used as the background for each workbook.
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: BatchWorkbookPdfExport <inputFolder> <outputFolder> <backgroundImagePath>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];
            string backgroundImagePath = args[2];

            // Validate input folder
            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder does not exist: {inputFolder}");
                return;
            }

            // Ensure output folder exists
            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error: Could not create output folder '{outputFolder}'. {ex.Message}");
                    return;
                }
            }

            // Validate background image file
            if (!File.Exists(backgroundImagePath))
            {
                Console.WriteLine($"Error: Background image file not found: {backgroundImagePath}");
                return;
            }

            // Load the background image once into a byte array (shared data)
            byte[] backgroundBytes;
            try
            {
                backgroundBytes = File.ReadAllBytes(backgroundImagePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Unable to read background image file. {ex.Message}");
                return;
            }

            // Get all Excel files in the input folder (top level only)
            string[] excelFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);

            if (excelFiles.Length == 0)
            {
                Console.WriteLine($"No Excel files (*.xlsx) found in folder: {inputFolder}");
                return;
            }

            Console.WriteLine($"Found {excelFiles.Length} workbook(s). Starting processing...");

            foreach (string excelPath in excelFiles)
            {
                string fileName = Path.GetFileName(excelPath);
                Console.WriteLine($"Processing '{fileName}'...");

                try
                {
                    // Verify the workbook file still exists before loading
                    if (!File.Exists(excelPath))
                    {
                        Console.WriteLine($"  Skipped: File not found '{excelPath}'.");
                        continue;
                    }

                    // Load workbook
                    Workbook workbook = new Workbook(excelPath);

                    // Ensure there is at least one worksheet
                    if (workbook.Worksheets.Count == 0)
                    {
                        Console.WriteLine($"  Skipped: Workbook contains no worksheets.");
                        continue;
                    }

                    // Get the first worksheet
                    Worksheet firstSheet = workbook.Worksheets[0];

                    // Set background image using the shared byte array
                    firstSheet.BackgroundImage = backgroundBytes;

                    // Prepare PDF save options
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        OnePagePerSheet = true
                        // Additional options can be set here if needed
                    };

                    // Determine output PDF path
                    string pdfFileName = Path.GetFileNameWithoutExtension(fileName) + ".pdf";
                    string pdfOutputPath = Path.Combine(outputFolder, pdfFileName);

                    // Save workbook as PDF using the overload that accepts SaveOptions
                    workbook.Save(pdfOutputPath, pdfOptions);

                    Console.WriteLine($"  Success: PDF saved to '{pdfOutputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing '{fileName}': {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }
    }
}