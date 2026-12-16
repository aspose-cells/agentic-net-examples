// Title: Auto‑fit columns with AutoFitterOptions.ForRendering and export an XLSX workbook to PDF using Aspose.Cells for .NET
// Common Searches: C# how to auto‑fit worksheet columns for PDF rendering with Aspose.Cells | Aspose.Cells AutoFitterOptions.ForRendering example for XLSX to PDF conversion | Save Excel file as PDF after column autofit in .NET | Apply rendering‑specific column width calculation before PDF export in Aspose.Cells C# | Convert input.xlsx to output.pdf with column auto‑fit using Aspose.Cells
// Tags: AutoFitterOptions rendering column autofit | Aspose.Cells XLSX to PDF conversion | C# column autofit for PDF export | Aspose.Cells save workbook as PDF | apply AutoFitterOptions before PDF export

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsAutoFitPdf
{
    // The sample loads an XLSX workbook, creates an AutoFitterOptions object with ForRendering enabled, auto‑fits columns on each worksheet using this rendering‑specific setting, and then saves the workbook as a PDF, including basic file‑existence checks and exception handling.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If not supplied via command‑line arguments, use default names in the executable's directory.
            string inputPath = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            string outputPath = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.pdf");

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                    return;
                }

                // Load the XLSX workbook.
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded. Worksheets count: {workbook.Worksheets.Count}");

                // Create AutoFitterOptions and enable rendering‑specific behavior.
                AutoFitterOptions autoFitOptions = new AutoFitterOptions
                {
                    // When set to true, column widths are calculated based on the rendering engine,
                    // which yields more accurate results for PDF/HTML output.
                    ForRendering = true
                };

                // Apply the autofit options to every worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    sheet.AutoFitColumns(autoFitOptions);
                    Console.WriteLine($"Auto‑fitted columns in worksheet '{sheet.Name}'.");
                }

                // Save the workbook as PDF.
                workbook.Save(outputPath, SaveFormat.Pdf);
                Console.WriteLine($"PDF saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
