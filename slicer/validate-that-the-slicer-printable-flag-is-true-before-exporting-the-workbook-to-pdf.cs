// Title: Check and set slicer IsPrintable flag before saving an Excel workbook to PDF with Aspose.Cells for .NET
// Common Searches: how to verify slicer printable property in Aspose.Cells before exporting to PDF | Aspose.Cells C# set slicer IsPrintable to true when saving workbook as PDF | validate slicer printable flag for each worksheet using Aspose.Cells .NET | export Excel to PDF ensuring slicers appear using Aspose.Cells | C# iterate workbook slicers and enable printing before PDF conversion
// Tags: slicer printable flag Aspose.Cells | C# workbook to PDF with slicer validation | Aspose.Cells PDF export slicer visibility | iterate worksheets slicers collection Aspose.Cells | PdfSaveOptions OnePagePerSheet compliance

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers;   // Required for Slicer class
using Aspose.Cells.Rendering;

namespace SlicerPdfExport
{
    // The example loads an Excel workbook, iterates through all worksheets' slicers, checks the IsPrintable property and sets it to true when needed, then saves the workbook as a PDF using PdfSaveOptions configured for one page per sheet and PDF/A‑1b compliance, applying an Aspose.Cells license if available.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Validate input arguments
            // -----------------------------------------------------------------
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: SlicerPdfExport <input_excel_file_path>");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            // -----------------------------------------------------------------
            // 2. (Optional) Apply Aspose.Cells license if a license file is present
            // -----------------------------------------------------------------
            ApplyLicenseIfExists();

            try
            {
                // -----------------------------------------------------------------
                // 3. Load the workbook
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // -----------------------------------------------------------------
                // 4. Validate slicer printable flag
                // -----------------------------------------------------------------
                bool allSlicersPrintable = ValidateAndFixSlicerPrintableFlag(workbook);

                if (!allSlicersPrintable)
                {
                    Console.WriteLine("One or more slicers had their printable flag set to false. The flag has been corrected to true.");
                }
                else
                {
                    Console.WriteLine("All slicers already have the printable flag set to true.");
                }

                // -----------------------------------------------------------------
                // 5. Export to PDF
                // -----------------------------------------------------------------
                string outputPdfPath = Path.ChangeExtension(inputPath, ".pdf");
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    Compliance = PdfCompliance.PdfA1b
                };

                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Workbook exported to PDF successfully: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static bool ValidateAndFixSlicerPrintableFlag(Workbook workbook)
        {
            bool allPrintable = true;

            try
            {
                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // The Slicers collection is accessed via the sheet's Slicers property.
                    foreach (Slicer slicer in sheet.Slicers)
                    {
                        if (!slicer.IsPrintable)
                        {
                            Console.WriteLine($"Slicer \"{slicer.Name}\" on sheet \"{sheet.Name}\" has IsPrintable = false. Setting to true.");
                            slicer.IsPrintable = true;
                            allPrintable = false;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while validating slicers: {ex.Message}");
                // In case of error, assume not all slicers are printable to be safe.
                allPrintable = false;
            }

            return allPrintable;
        }

        /// <summary>
        /// Attempts to set a license for Aspose.Cells if a license file named
        /// "Aspose.Cells.lic" is found in the same directory as the executable.
        /// If the file is missing or loading fails, the library runs in evaluation mode.
        /// </summary>
        private static void ApplyLicenseIfExists()
        {
            try
            {
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                string licensePath = Path.Combine(exeDir, "Aspose.Cells.lic");

                if (File.Exists(licensePath))
                {
                    Aspose.Cells.License license = new Aspose.Cells.License();
                    license.SetLicense(licensePath);
                    Console.WriteLine("Aspose.Cells license applied successfully.");
                }
                else
                {
                    Console.WriteLine("License file not found. Running in evaluation mode.");
                }
            }
            catch (Exception licEx)
            {
                Console.WriteLine($"Failed to apply license: {licEx.Message}");
                Console.WriteLine("Continuing in evaluation mode.");
            }
        }
    }
}
