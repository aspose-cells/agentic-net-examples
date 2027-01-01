// Title: Set a VLOOKUP formula with comma separators in a newly added worksheet using Aspose.Cells for .NET (C#)
// Common Searches: how to assign a VLOOKUP formula with commas to a cell using Aspose.Cells C# | Aspose.Cells C# add new worksheet and set VLOOKUP formula | using Cell.Formula property to insert VLOOKUP in an Aspose.Cells workbook | calculate VLOOKUP result after adding a worksheet with Aspose.Cells | save workbook containing VLOOKUP formula as XLSX with Aspose.Cells .NET
// Tags: Cell.Formula VLOOKUP comma separator | add worksheet set formula Aspose.Cells | populate lookup table source worksheet Aspose.Cells | calculate workbook formulas Aspose.Cells | save workbook as Xlsx Aspose.Cells

using System;
using Aspose.Cells;

namespace VlookupDemo
{
    // The example creates an XLSX workbook, builds a key/value lookup table on the first sheet, adds a second sheet, assigns a VLOOKUP formula using comma separators via the Cell.Formula property, forces calculation of all formulas, saves the file, and prints the lookup key, result, and stored formula to the console.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // 1. Prepare the lookup table on the first worksheet
                // -------------------------------------------------
                Worksheet sourceSheet = workbook.Worksheets[0];
                sourceSheet.Name = "Source";

                // Fill column A with keys and column B with values
                sourceSheet.Cells["A1"].PutValue("Key");
                sourceSheet.Cells["B1"].PutValue("Value");
                sourceSheet.Cells["A2"].PutValue("Apple");
                sourceSheet.Cells["B2"].PutValue(10);
                sourceSheet.Cells["A3"].PutValue("Banana");
                sourceSheet.Cells["B3"].PutValue(20);
                sourceSheet.Cells["A4"].PutValue("Cherry");
                sourceSheet.Cells["B4"].PutValue(30);
                sourceSheet.Cells["A5"].PutValue("Date");
                sourceSheet.Cells["B5"].PutValue(40);

                // -------------------------------------------------
                // 2. Add a new worksheet where the VLOOKUP will be used
                // -------------------------------------------------
                int lookupSheetIndex = workbook.Worksheets.Add();
                Worksheet lookupSheet = workbook.Worksheets[lookupSheetIndex];
                lookupSheet.Name = "Lookup";

                // Put a lookup key that exists in the source table
                lookupSheet.Cells["A2"].PutValue("Cherry");

                // -------------------------------------------------
                // 3. Set the VLOOKUP formula using comma separators
                // -------------------------------------------------
                // Formula syntax: =VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])
                // Using commas as argument separators (standard for US locale)
                string vlookupFormula = "=VLOOKUP(A2,Source!$A$2:$B$5,2,FALSE)";
                lookupSheet.Cells["B2"].Formula = vlookupFormula;

                // Optional: Show the formula text in another cell for verification
                lookupSheet.Cells["C2"].PutValue("Formula:");
                lookupSheet.Cells["D2"].PutValue(vlookupFormula);

                // -------------------------------------------------
                // 4. Calculate all formulas in the workbook
                // -------------------------------------------------
                workbook.CalculateFormula();

                // -------------------------------------------------
                // 5. Save the workbook to disk
                // -------------------------------------------------
                string outputPath = "VlookupDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                // -------------------------------------------------
                // 6. Output the result to the console
                // -------------------------------------------------
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine($"Lookup key (A2): {lookupSheet.Cells["A2"].StringValue}");
                Console.WriteLine($"VLOOKUP result (B2): {lookupSheet.Cells["B2"].StringValue}");
                Console.WriteLine($"Formula stored in B2: {lookupSheet.Cells["B2"].Formula}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the VLOOKUP workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
