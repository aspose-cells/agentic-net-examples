using System;
using System.IO;
using Aspose.Cells;

namespace CellVsWorkbookCalculationComparison
{
    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Create a workbook with sample data and formulas
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Simple numeric data
            sheet.Cells["A1"].PutValue(10);
            sheet.Cells["A2"].PutValue(20);
            sheet.Cells["A3"].PutValue(30);

            // Formula that sums the three numbers
            Cell formulaCell = sheet.Cells["B1"];
            formulaCell.Formula = "=SUM(A1:A3)";

            // Add a second sheet to test cross‑sheet references
            int sheet2Index = workbook.Worksheets.Add();               // Add returns the new sheet index
            Worksheet sheet2 = workbook.Worksheets[sheet2Index];
            sheet2.Name = "DataSheet";
            sheet2.Cells["C1"].PutValue(5);
            sheet2.Cells["C2"].PutValue(15);

            // Formula on first sheet that references the second sheet
            Cell crossSheetFormula = sheet.Cells["B2"];
            crossSheetFormula.Formula = "=SUM(DataSheet!C1:C2)";

            // ------------------------------------------------------------
            // 2. Calculate the first formula using Cell.Calculate()
            // ------------------------------------------------------------
            object cellCalcResultB1 = null;
            object cellCalcResultB2 = null;
            try
            {
                // Cell.Calculate requires CalculationOptions
                CalculationOptions calcOptions = new CalculationOptions();

                // Calculate each cell individually
                formulaCell.Calculate(calcOptions);
                cellCalcResultB1 = formulaCell.Value; // retrieve the calculated value

                crossSheetFormula.Calculate(calcOptions);
                cellCalcResultB2 = crossSheetFormula.Value; // retrieve the calculated value

                Console.WriteLine("Result of Cell.Calculate() for B1: " + Convert.ToString(cellCalcResultB1));
                Console.WriteLine("Result of Cell.Calculate() for B2: " + Convert.ToString(cellCalcResultB2));
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during Cell.Calculate(): " + ex.Message);
                return;
            }

            // ------------------------------------------------------------
            // 3. Calculate the whole workbook using Workbook.CalculateFormula()
            // ------------------------------------------------------------
            try
            {
                workbook.CalculateFormula();
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during Workbook.CalculateFormula(): " + ex.Message);
                return;
            }

            // ------------------------------------------------------------
            // 4. Retrieve the values after full workbook calculation
            // ------------------------------------------------------------
            object workbookCalcResultB1 = sheet.Cells["B1"].Value;
            object workbookCalcResultB2 = sheet.Cells["B2"].Value;

            Console.WriteLine("Result of Workbook.CalculateFormula() for B1: " + Convert.ToString(workbookCalcResultB1));
            Console.WriteLine("Result of Workbook.CalculateFormula() for B2: " + Convert.ToString(workbookCalcResultB2));

            // ------------------------------------------------------------
            // 5. Compare the two results for each cell
            // ------------------------------------------------------------
            bool isConsistentB1 = AreValuesEqual(cellCalcResultB1, workbookCalcResultB1);
            bool isConsistentB2 = AreValuesEqual(cellCalcResultB2, workbookCalcResultB2);

            Console.WriteLine();
            Console.WriteLine("Consistency Check:");
            Console.WriteLine($"B1 - Cell.Calculate vs Workbook.CalculateFormula: {(isConsistentB1 ? "Consistent" : "Inconsistent")}");
            Console.WriteLine($"B2 - Cell.Calculate vs Workbook.CalculateFormula: {(isConsistentB2 ? "Consistent" : "Inconsistent")}");

            // ------------------------------------------------------------
            // 6. Save the workbook for manual inspection (optional)
            // ------------------------------------------------------------
            try
            {
                string outPath = "CellVsWorkbookCalculationResult.xlsx";

                // Ensure the directory exists
                string outDir = Path.GetDirectoryName(outPath);
                if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }

                workbook.Save(outPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error saving workbook: " + ex.Message);
            }
        }

        /// <summary>
        /// Helper method to compare two calculation results.
        /// Handles numeric tolerance and nulls.
        /// </summary>
        private static bool AreValuesEqual(object val1, object val2)
        {
            if (val1 == null && val2 == null) return true;
            if (val1 == null || val2 == null) return false;

            // Try numeric comparison with tolerance
            if (IsNumeric(val1) && IsNumeric(val2))
            {
                double d1 = Convert.ToDouble(val1);
                double d2 = Convert.ToDouble(val2);
                return Math.Abs(d1 - d2) < 1e-9;
            }

            // Fallback to string comparison
            return string.Equals(Convert.ToString(val1), Convert.ToString(val2), StringComparison.Ordinal);
        }

        /// <summary>
        /// Determines whether an object is numeric.
        /// </summary>
        private static bool IsNumeric(object obj)
        {
            return obj is sbyte || obj is byte ||
                   obj is short || obj is ushort ||
                   obj is int || obj is uint ||
                   obj is long || obj is ulong ||
                   obj is float || obj is double ||
                   obj is decimal;
        }
    }
}