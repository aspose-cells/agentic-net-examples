// Title: Recalculate all Excel formulas with Workbook.CalculateFormula and export the workbook to PDF using Aspose.Cells for .NET (C#)
// Common Searches: how to force formula recalculation in Aspose.Cells before saving as PDF in C# | Aspose.Cells C# recalculate workbook formulas then convert to PDF | C# program to load Excel, calculate all formulas, and export to PDF with Aspose.Cells | using Workbook.CalculateFormula to update formulas prior to PDF export in .NET | command line tool for Excel to PDF conversion with formula evaluation using Aspose.Cells
// Tags: Workbook.CalculateFormula usage | Aspose.Cells PDF export after calculation | Excel to PDF conversion with formula evaluation | C# command‑line workbook conversion Aspose.Cells | dynamic SaveFormat selection Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace RecalculateAndConvert
{
    // The example loads an Excel workbook, forces a full formula recalculation with Workbook.CalculateFormula, selects the appropriate SaveFormat based on the output file extension (e.g., PDF), and saves the workbook to the desired format while handling missing files and unsupported extensions.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output paths.
            // Use command‑line arguments if supplied; otherwise fall back to default files in the executable directory.
            string inputPath = (args.Length >= 1 && !string.IsNullOrWhiteSpace(args[0]))
                ? args[0]
                : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");

            string outputPath = (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
                ? args[1]
                : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.pdf");

            try
            {
                // Verify that the input file exists before attempting to load it.
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Recalculate all formulas in the workbook.
                workbook.CalculateFormula();

                // Choose the appropriate SaveFormat based on the output file extension.
                string extension = Path.GetExtension(outputPath).ToLowerInvariant();
                SaveFormat saveFormat;

                switch (extension)
                {
                    case ".pdf":
                        saveFormat = SaveFormat.Pdf;
                        break;
                    case ".xlsx":
                        saveFormat = SaveFormat.Xlsx;
                        break;
                    case ".xls":
                        saveFormat = SaveFormat.Excel97To2003;
                        break;
                    case ".csv":
                        saveFormat = SaveFormat.Csv;
                        break;
                    case ".html":
                        saveFormat = SaveFormat.Html;
                        break;
                    case ".png":
                        saveFormat = SaveFormat.Png;
                        break;
                    // Image formats other than PNG are not supported in this version; map them to PNG as a fallback.
                    case ".jpeg":
                    case ".jpg":
                        saveFormat = SaveFormat.Png;
                        break;
                    default:
                        Console.Error.WriteLine($"Error: Unsupported output file extension '{extension}'.");
                        return;
                }

                // Save the workbook in the requested format.
                workbook.Save(outputPath, saveFormat);

                Console.WriteLine($"Success: Workbook has been recalculated and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output full exception details for troubleshooting.
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}
