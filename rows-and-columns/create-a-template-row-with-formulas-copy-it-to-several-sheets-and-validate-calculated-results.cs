// Title: Copy a template worksheet with a SUM formula to multiple sheets and validate totals using Aspose.Cells for .NET
// Common Searches: asp.net copy worksheet with formulas and recalculate using Aspose.Cells | how to duplicate a template sheet and verify SUM results in C# Aspose.Cells | Aspose.Cells generate multiple sheets from a template row and check calculated totals | C# program to copy a worksheet, randomize cell values, and validate formula output with Aspose.Cells | validate Excel SUM formula across copied worksheets using Aspose.Cells for .NET | calculate and compare totals after modifying cells in copied sheets Aspose.Cells
// Tags: copy worksheet with formulas Aspose.Cells | template row SUM formula C# | duplicate sheets and recalculate Aspose.Cells | randomize cell values in copied worksheets | validate worksheet totals Aspose.Cells | calculate workbook formulas programmatically

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace TemplateRowCopyAndValidate
{
    // The example creates a workbook, builds a template sheet containing headers, sample data rows, and a SUM formula in row 5, then copies this sheet three times. Each copied sheet receives random price values, the workbook recalculates all formulas, and a validation routine compares the manually summed prices with the formula result, outputting PASS/FAIL for each sheet before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the default (template) worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(); // default format is Xlsx
                Worksheet templateSheet = workbook.Worksheets[0];
                templateSheet.Name = "Template";

                // ---------------------------------------------------------------
                // 2. Build the template row with data and a formula
                // ---------------------------------------------------------------
                // Header
                templateSheet.Cells["A1"].PutValue("Item");
                templateSheet.Cells["B1"].PutValue("Price");

                // Sample data rows (rows 2-4)
                var items = new[] { "Apple", "Orange", "Banana" };
                var prices = new[] { 2.5, 1.8, 3.0 };

                for (int i = 0; i < items.Length; i++)
                {
                    int row = i + 2; // Excel rows are 1‑based
                    templateSheet.Cells[$"A{row}"].PutValue(items[i]);
                    templateSheet.Cells[$"B{row}"].PutValue(prices[i]);
                }

                // Formula row (row 5) – sum of B2:B4
                int formulaRow = 5;
                templateSheet.Cells[$"A{formulaRow}"].PutValue("Total:");
                templateSheet.Cells[$"B{formulaRow}"].Formula = $"=SUM(B2:B{formulaRow - 1})";

                // ---------------------------------------------------------------
                // 3. Create copies of the template sheet
                // ---------------------------------------------------------------
                int copiesCount = 3; // number of additional sheets
                List<Worksheet> copiedSheets = new List<Worksheet>();

                for (int i = 1; i <= copiesCount; i++)
                {
                    // Add a copy of the template sheet
                    int newIndex = workbook.Worksheets.AddCopy(templateSheet.Name);
                    Worksheet copy = workbook.Worksheets[newIndex];
                    copy.Name = $"Sheet{i}";
                    copiedSheets.Add(copy);
                }

                // ---------------------------------------------------------------
                // 4. Modify data in each copied sheet to produce different totals
                // ---------------------------------------------------------------
                Random rnd = new Random();
                foreach (Worksheet sheet in copiedSheets)
                {
                    // Overwrite the price values with random numbers
                    for (int row = 2; row <= 4; row++)
                    {
                        double randomPrice = Math.Round(rnd.NextDouble() * 10 + 1, 2); // 1.00 – 11.00
                        sheet.Cells[$"B{row}"].PutValue(randomPrice);
                    }
                }

                // ---------------------------------------------------------------
                // 5. Calculate all formulas in the workbook
                // ---------------------------------------------------------------
                workbook.CalculateFormula();

                // ---------------------------------------------------------------
                // 6. Validate the calculated totals for each sheet
                // ---------------------------------------------------------------
                Console.WriteLine("Validation Results:");
                ValidateSheet(templateSheet); // also validate the original template

                foreach (Worksheet sheet in copiedSheets)
                {
                    ValidateSheet(sheet);
                }

                // ---------------------------------------------------------------
                // 7. Save the workbook (optional – demonstrates the result)
                // ---------------------------------------------------------------
                string outputPath = "TemplateRowCopyResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <param name="sheet">Worksheet to validate.</param>
        private static void ValidateSheet(Worksheet sheet)
        {
            // Determine the rows that contain price data (B2:B4)
            double sum = 0.0;
            for (int row = 2; row <= 4; row++)
            {
                object val = sheet.Cells[$"B{row}"].Value;
                if (val is double d)
                {
                    sum += d;
                }
                else if (val is int i)
                {
                    sum += i;
                }
                else
                {
                    // If the cell is empty or non‑numeric, treat as zero
                }
            }

            // Read the calculated total from the formula cell (B5)
            object totalObj = sheet.Cells["B5"].Value;
            double total = 0.0;
            if (totalObj is double td) total = td;
            else if (totalObj is int ti) total = ti;
            else if (double.TryParse(totalObj?.ToString(), out double parsed)) total = parsed;

            // Compare with a tolerance to account for floating‑point rounding
            const double tolerance = 0.0001;
            bool isValid = Math.Abs(sum - total) < tolerance;

            Console.WriteLine($"{sheet.Name}: Expected Total = {sum:F2}, Calculated Total = {total:F2} => {(isValid ? "PASS" : "FAIL")}");
        }
    }
}
