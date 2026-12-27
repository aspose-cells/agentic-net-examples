using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.LowCode;

namespace AsposeCellsFormulaToPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Default file names (ensure they exist in the working directory)
                inputPath = "input.xlsx";
                outputPath = "output.pdf";
                Console.WriteLine("Usage: AsposeCellsFormulaToPdf.exe <input.xlsx> <output.pdf>");
                Console.WriteLine($"No arguments supplied, falling back to default files: {inputPath} -> {outputPath}");
            }

            // Validate input file
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Optional: Apply license if a license file is present
                ApplyLicenseIfExists();

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Ensure formulas are calculated
                // Set calculation mode to Manual to avoid automatic recalculation during load
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;
                // Force full calculation of all formulas in the workbook
                workbook.CalculateFormula();

                // Prepare PDF save options (static values will be written)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example options – adjust as needed
                    OnePagePerSheet = true,
                    Compliance = PdfCompliance.PdfA1b,
                    // Ensure that the PDF contains the calculated values, not the formulas
                    // (this is the default behavior when formulas are already calculated)
                };

                // Save the workbook as PDF using the options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully converted \"{Path.GetFileName(inputPath)}\" to PDF with static formula results.");
                Console.WriteLine($"Output file: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Loads an Aspose.Cells license from "Aspose.Cells.lic" if the file exists in the executable directory.
        /// </summary>
        private static void ApplyLicenseIfExists()
        {
            string licensePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Aspose.Cells.lic");
            if (File.Exists(licensePath))
            {
                try
                {
                    License license = new License();
                    license.SetLicense(licensePath);
                    Console.WriteLine("Aspose.Cells license applied successfully.");
                }
                catch (Exception licEx)
                {
                    Console.Error.WriteLine("Failed to apply Aspose.Cells license:");
                    Console.Error.WriteLine(licEx.Message);
                }
            }
            else
            {
                Console.WriteLine("License file not found. Running in evaluation mode (watermarks may appear).");
            }
        }
    }
}