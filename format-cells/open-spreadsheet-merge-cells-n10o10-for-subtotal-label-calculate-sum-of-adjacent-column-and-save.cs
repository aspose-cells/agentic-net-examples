// Title: Merge cells N10:O10, add a Subtotal label, and insert a SUM formula in column M using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells merge N10 O10 and add Subtotal label | Aspose.Cells set SUM formula for column M programmatically | Save Excel workbook after merging cells and applying formula with Aspose.Cells .NET | Create Excel file with merged cells and subtotal using Aspose.Cells C# | Aspose.Cells calculate =SUM(M1:M9) and write result to workbook
// Tags: merge range N10 O10 Aspose.Cells | write Subtotal label to merged cells C# | apply SUM(M1:M9) formula Aspose.Cells | evaluate workbook formulas Aspose.Cells .NET | export workbook to XLSX using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

// The example loads an existing workbook (or creates a new one), merges cells N10:O10 on the first worksheet, writes "Subtotal" into the merged range, assigns the formula =SUM(M1:M9) to cell M10, forces formula evaluation, and saves the file as an XLSX document, handling any errors that may occur.
class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed or pass via command‑line arguments
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a new one
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                workbook = new Workbook(); // creates a blank workbook

                // Optional: add some sample data for the sum calculation
                Worksheet wsNew = workbook.Worksheets[0];
                Cells cNew = wsNew.Cells;
                for (int i = 0; i < 9; i++)
                {
                    cNew[i, 12].PutValue(i + 1); // column M (index 12)
                }
            }

            // Work with the first worksheet (index 0)
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // ------------------------------------------------------------
            // 1. Merge cells N10:O10 (zero‑based indices: row 9, column 13)
            // ------------------------------------------------------------
            AsposeRange mergeRange = cells.CreateRange("N10", "O10");
            mergeRange.Merge();

            // Put the subtotal label into the merged range (left‑most cell)
            cells["N10"].PutValue("Subtotal");

            // ------------------------------------------------------------
            // 2. Calculate the sum of the adjacent column (column M)
            //    Assuming the data to be summed is in rows 1‑9 of column M.
            // ------------------------------------------------------------
            cells["M10"].Formula = "=SUM(M1:M9)";

            // Ensure formulas are evaluated
            workbook.CalculateFormula();

            // ------------------------------------------------------------
            // 3. Save the modified workbook
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook processed successfully. Saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any errors – do not hide failures
            Console.Error.WriteLine("An error occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
