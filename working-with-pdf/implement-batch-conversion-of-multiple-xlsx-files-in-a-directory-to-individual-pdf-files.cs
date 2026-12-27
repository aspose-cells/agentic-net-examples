using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace BatchXlsxToPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the source directory containing XLSX files.
            // If a path is supplied as the first argument, use it; otherwise use the current directory.
            string sourceDirectory = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            if (!Directory.Exists(sourceDirectory))
            {
                Console.WriteLine($"Error: The specified directory does not exist: {sourceDirectory}");
                return;
            }

            // Create an output folder named "PdfOutput" inside the source directory.
            string outputDirectory = Path.Combine(sourceDirectory, "PdfOutput");
            try
            {
                Directory.CreateDirectory(outputDirectory);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating output directory '{outputDirectory}': {ex.Message}");
                return;
            }

            // Find all .xlsx files in the source directory (non‑recursive).
            string[] xlsxFiles = Directory.GetFiles(sourceDirectory, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (xlsxFiles.Length == 0)
            {
                Console.WriteLine("No XLSX files were found in the specified directory.");
                return;
            }

            // Optional: Load a license file if it exists next to the executable.
            // This prevents evaluation watermarks.
            string licensePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Aspose.Cells.lic");
            if (File.Exists(licensePath))
            {
                try
                {
                    var license = new Aspose.Cells.License();
                    license.SetLicense(licensePath);
                    Console.WriteLine("Aspose.Cells license loaded successfully.");
                }
                catch (Exception licEx)
                {
                    Console.WriteLine($"Warning: Failed to load license file. {licEx.Message}");
                }
            }

            Console.WriteLine($"Starting batch conversion of {xlsxFiles.Length} file(s) from '{sourceDirectory}' to PDF.");

            foreach (string xlsxPath in xlsxFiles)
            {
                string fileName = Path.GetFileName(xlsxPath);
                try
                {
                    Console.WriteLine($"Processing '{fileName}'...");

                    // Load the workbook.
                    Workbook workbook = new Workbook(xlsxPath);

                    // Ensure all formulas are calculated before saving.
                    workbook.CalculateFormula();

                    // Prepare PDF save options (customizable as needed).
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        // Example options – adjust according to requirements.
                        OnePagePerSheet = false,
                        Compliance = PdfCompliance.PdfA1b
                    };

                    // Determine the output PDF path.
                    string pdfPath = Path.Combine(outputDirectory,
                        Path.GetFileNameWithoutExtension(xlsxPath) + ".pdf");

                    // Save the workbook as PDF.
                    workbook.Save(pdfPath, pdfOptions);

                    Console.WriteLine($"Successfully saved PDF: {pdfPath}");
                }
                catch (Exception fileEx)
                {
                    Console.WriteLine($"Error converting '{fileName}': {fileEx.Message}");
                }
            }

            Console.WriteLine("Batch conversion completed.");
        }
    }
}