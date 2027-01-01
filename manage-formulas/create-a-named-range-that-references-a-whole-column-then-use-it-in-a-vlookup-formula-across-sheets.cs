using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // -------------------------------------------------
            // Sheet 1: Data (contains the lookup table)
            // -------------------------------------------------
            Worksheet dataSheet = workbook.Worksheets[0];
            dataSheet.Name = "Data";

            // Populate column A with keys and column B with values
            dataSheet.Cells["A1"].PutValue("Key");
            dataSheet.Cells["B1"].PutValue("Value");

            dataSheet.Cells["A2"].PutValue("Apple");
            dataSheet.Cells["B2"].PutValue(10);

            dataSheet.Cells["A3"].PutValue("Banana");
            dataSheet.Cells["B3"].PutValue(20);

            dataSheet.Cells["A4"].PutValue("Cherry");
            dataSheet.Cells["B4"].PutValue(30);

            // -------------------------------------------------
            // Define a named range that references the whole column A of the Data sheet
            // -------------------------------------------------
            // Add a global name (sheet index 0 = workbook level)
            int nameIndex = workbook.Worksheets.Names.Add("KeyColumn");
            Name keyColumnName = workbook.Worksheets.Names[nameIndex];
            // RefersTo must start with '=' and include the sheet name
            keyColumnName.RefersTo = "=Data!$A:$A";

            // -------------------------------------------------
            // Sheet 2: Lookup (uses VLOOKUP with the named range)
            // -------------------------------------------------
            int lookupSheetIdx = workbook.Worksheets.Add();
            Worksheet lookupSheet = workbook.Worksheets[lookupSheetIdx];
            lookupSheet.Name = "Lookup";

            // Header
            lookupSheet.Cells["A1"].PutValue("Lookup Key");
            lookupSheet.Cells["B1"].PutValue("Result");

            // The key we want to find
            lookupSheet.Cells["A2"].PutValue("Banana");

            // VLOOKUP formula using the named range
            // Syntax: VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])
            // Here table_array is the whole column A (named range), we want the value from column B,
            // so we need to offset by 1 column. Since the named range only covers column A,
            // we will use a two‑column range in the formula: Data!$A:$B.
            // To keep the example simple, we will reference the full two‑column range directly.
            // Alternatively, you could define another named range for $A:$B.
            lookupSheet.Cells["B2"].Formula = "=VLOOKUP(A2, Data!$A:$B, 2, FALSE)";

            // -------------------------------------------------
            // Calculate all formulas
            // -------------------------------------------------
            workbook.CalculateFormula();

            // Retrieve and display the result
            var result = lookupSheet.Cells["B2"].Value;
            Console.WriteLine($"VLOOKUP result for '{lookupSheet.Cells["A2"].StringValue}': {result}");

            // -------------------------------------------------
            // Save the workbook
            // -------------------------------------------------
            string outputPath = "NamedRangeVlookup.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}