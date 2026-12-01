// Title: Retrieve a cell's exact formula text using Aspose.Cells GetFormula method in C#
// Common Searches: C# Aspose.Cells GetFormula example to read formula from a cell | How to obtain raw A1‑style formula string with Aspose.Cells .NET | Aspose.Cells retrieve formula text without locale conversion | Extract formula from B2 using Aspose.Cells API in C# | GetFormula(false, false) usage in Aspose.Cells for .NET
// Tags: Aspose.Cells GetFormula A1 notation | extract cell formula string C# | calculate workbook after formula extraction Aspose.Cells | save workbook to XLSX using Aspose.Cells | populate worksheet values Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;

namespace FormulaTextDemo
{
    // The example creates a new workbook, fills column A with values 1‑5, assigns the formula "=SUM(A1:A5)" to cell B2, retrieves the exact formula text with GetFormula(false, false), calculates the workbook to evaluate the formula, and saves the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate column A with sample values (1‑5).
                for (int i = 0; i < 5; i++)
                {
                    // Cells are zero‑based: row i, column 0 => A(i+1)
                    sheet.Cells[i, 0].PutValue(i + 1);
                }

                // 3. Set a formula in B2 that sums A1:A5.
                Cell formulaCell = sheet.Cells[1, 1]; // B2
                formulaCell.Formula = "=SUM(A1:A5)";

                // 4. Retrieve the exact textual representation of the formula.
                //    GetFormula(bool isR1C1, bool isLocal) – false/false returns A1 notation without locale conversion.
                string formulaText = formulaCell.GetFormula(false, false);

                // 5. Output the formula information.
                Console.WriteLine("Formula set in B2: " + formulaCell.Formula);
                Console.WriteLine("Formula retrieved via GetFormula: " + formulaText);

                // 6. Calculate the workbook to evaluate the formula result.
                workbook.CalculateFormula();
                Console.WriteLine("Calculated value in B2: " + formulaCell.Value);

                // 7. Save the workbook (overwrite if it already exists).
                string outputPath = "FormulaTextDemo.xlsx";
                if (File.Exists(outputPath))
                {
                    File.Delete(outputPath);
                }
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved to: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
