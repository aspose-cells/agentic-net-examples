// Title: Recalculate formulas only on worksheets containing volatile functions before saving to PDF with Aspose.Cells for .NET
// Common Searches: C# detect volatile Excel functions and recalculate only those worksheets using Aspose.Cells | Selective worksheet calculation in Aspose.Cells prior to PDF export | How to use CalculationOptions with CalculateFormula for volatile functions in Aspose.Cells .NET | Export Excel workbook to PDF/A-1b after recalculating sheets that contain NOW or RAND | Iterate worksheets and recalculate formulas only when volatile functions are present in C#
// Tags: volatile function detection Aspose.Cells | selective worksheet recalculation .NET | CalculateFormula with CalculationOptions Aspose.Cells | PdfSaveOptions PDF/A-1b Aspose.Cells | one page per sheet PDF export Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace RecalculateVolatileFormulas
{
    // The example loads an Excel workbook, scans each worksheet for formulas that include volatile functions (e.g., NOW, TODAY, RAND, OFFSET, INDIRECT, INFO, CELL), recalculates formulas only on those worksheets using CalculationOptions with recursive mode, and then saves the workbook as a PDF/A‑1b file with one page per sheet via PdfSaveOptions.
    class Program
    {
        // List of common volatile functions (uppercase, without surrounding spaces)
        private static readonly string[] VolatileFunctions = new[]
        {
            "NOW()", "TODAY()", "RAND()", "RANDBETWEEN()", "OFFSET(", "INDIRECT(", "INFO(", "CELL(",
            "NOW", "TODAY", "RAND", "RANDBETWEEN", "OFFSET", "INDIRECT", "INFO", "CELL"
        };

        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            const string inputPath = "input.xlsx";
            const string outputPath = "output.pdf";

            try
            {
                // Load the workbook
                var workbook = new Workbook(inputPath);

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    bool needsRecalc = false;

                    // Scan cells that contain formulas
                    int maxRow = sheet.Cells.MaxDataRow;
                    int maxCol = sheet.Cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow && !needsRecalc; row++)
                    {
                        for (int col = 0; col <= maxCol && !needsRecalc; col++)
                        {
                            var cell = sheet.Cells[row, col];
                            string formula = cell.Formula;

                            if (!string.IsNullOrEmpty(formula) && ContainsVolatileFunction(formula))
                            {
                                needsRecalc = true;
                            }
                        }
                    }

                    // Recalculate only if a volatile function was found
                    if (needsRecalc)
                    {
                        Console.WriteLine($"Recalculating formulas in worksheet: {sheet.Name}");
                        var calcOptions = new CalculationOptions();
                        // true = recursive (recalculate dependent sheets as well)
                        sheet.CalculateFormula(calcOptions, true);
                    }
                }

                // Prepare PDF save options (optional customizations)
                var pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    Compliance = PdfCompliance.PdfA1b // Example: generate PDF/A-1b compliant file
                };

                // Save the workbook as PDF
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook successfully saved as PDF to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        private static bool ContainsVolatileFunction(string formula)
        {
            if (string.IsNullOrEmpty(formula))
                return false;

            string upperFormula = formula.ToUpperInvariant();

            foreach (string volatileFunc in VolatileFunctions)
            {
                if (upperFormula.Contains(volatileFunc))
                    return true;
            }

            return false;
        }
    }
}
