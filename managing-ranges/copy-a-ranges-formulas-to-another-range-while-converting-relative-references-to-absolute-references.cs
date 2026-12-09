// Title: Copy a range of formulas and convert relative references to absolute using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy formulas from one range to another with absolute references | How to convert relative cell references to absolute when copying formulas in Aspose.Cells | C# example for copying Excel formulas and fixing references using Aspose.Cells | Aspose.Cells .NET copy range D1:D3 to G1 with $A$1 style references | Convert Excel formula references to absolute while copying with Aspose.Cells
// Tags: range formula copy Aspose.Cells | absolute reference conversion C# | Aspose.Cells formula transformation | Excel formula copy with absolute references .NET | Aspose.Cells cell reference handling

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace CopyFormulasAbsolute
{
    // The example loads or creates a workbook, extracts formulas from a source range, converts each formula's relative references to absolute ($A$1) form using a regular expression, writes the transformed formulas to a destination range, and saves the result as an XLSX file.
    class Program
    {
        // Alias to avoid ambiguity with System.Range
        private static AsposeRange CreateAsposeRange(Cells cells, string address) => cells.CreateRange(address);

        /// <param name="formula">The original formula string (must start with '=')</param>
        /// <returns>Formula with absolute references</returns>
        private static string ConvertFormulaToAbsolute(string formula)
        {
            if (string.IsNullOrEmpty(formula) || !formula.StartsWith("="))
                return formula;

            // Match column letters (A‑Z, up to 3 letters) followed by row numbers,
            // ensuring the match is not already preceded by a '$'.
            const string pattern = @"(?<!\$)([A-Z]{1,3})(\d+)";
            return Regex.Replace(formula, pattern, m => $"${m.Groups[1].Value}${m.Groups[2].Value}");
        }

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Load or create a workbook with sample data and formulas
                // -----------------------------------------------------------------
                const string inputPath = "input.xlsx";
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    Cells cells = ws.Cells;

                    // Populate sample numbers
                    cells["A1"].PutValue(10);
                    cells["A2"].PutValue(20);
                    cells["A3"].PutValue(30);
                    cells["B1"].PutValue(5);
                    cells["B2"].PutValue(15);
                    cells["B3"].PutValue(25);
                    cells["C1"].PutValue(2);
                    cells["C2"].PutValue(4);
                    cells["C3"].PutValue(6);

                    // Add formulas that use relative references
                    cells["D1"].Formula = "=A1+B1+C1";
                    cells["D2"].Formula = "=A2+B2+C2";
                    cells["D3"].Formula = "=A3+B3+C3";

                    // Save the source workbook (optional)
                    workbook.Save(inputPath);
                }

                // -----------------------------------------------------------------
                // 2. Define source and destination ranges
                // -----------------------------------------------------------------
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cellsCollection = worksheet.Cells;

                // Source range containing formulas (D1:D3 in this example)
                const string sourceRangeAddress = "D1:D3";
                AsposeRange sourceRange = CreateAsposeRange(cellsCollection, sourceRangeAddress);

                // Destination start cell (e.g., G1)
                const string destinationStartAddress = "G1";
                Cell destStartCell = cellsCollection[destinationStartAddress];
                int destStartRow = destStartCell.Row;
                int destStartColumn = destStartCell.Column;

                // -----------------------------------------------------------------
                // 3. Copy each formula, converting relative references to absolute
                // -----------------------------------------------------------------
                int srcFirstRow = sourceRange.FirstRow;
                int srcFirstColumn = sourceRange.FirstColumn;

                foreach (Cell srcCell in sourceRange)
                {
                    if (!srcCell.IsFormula) continue; // Skip non‑formula cells

                    string originalFormula = srcCell.Formula;
                    string absoluteFormula = ConvertFormulaToAbsolute(originalFormula);

                    int rowOffset = srcCell.Row - srcFirstRow;
                    int columnOffset = srcCell.Column - srcFirstColumn;
                    int destRow = destStartRow + rowOffset;
                    int destColumn = destStartColumn + columnOffset;

                    Cell destCell = cellsCollection[destRow, destColumn];
                    destCell.Formula = absoluteFormula;
                }

                // -----------------------------------------------------------------
                // 4. Save the result
                // -----------------------------------------------------------------
                const string outputPath = "output.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Formulas copied with absolute references to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
            }
        }
    }
}
