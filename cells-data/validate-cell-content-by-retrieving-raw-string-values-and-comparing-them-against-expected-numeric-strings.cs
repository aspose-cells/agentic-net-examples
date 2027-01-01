// Title: Validate Excel cell contents by comparing raw StringValue using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells get raw string value of a cell without formatting | How to compare Excel cell StringValue with expected numeric string in .NET | Validate cell data types by checking StringValue in Aspose.Cells workbook | Retrieve and verify raw string representation of numeric cells using Aspose.Cells | Aspose.Cells example for cell content validation against a dictionary of expected values
// Tags: Aspose.Cells retrieve raw cell stringvalue | C# compare cell StringValue with expected value | Excel numeric cell validation using Aspose.Cells | Aspose.Cells dictionary based cell content verification | Aspose.Cells unformatted string extraction C#

using System;
using System.Collections.Generic;
using Aspose.Cells;
using System.IO;

// The sample creates an Excel workbook, writes numeric and string data to cells A1‑A3, saves and reloads it, then uses a dictionary of expected raw string values. For each cell it reads the unformatted StringValue via Aspose.Cells, performs an ordinal string comparison with the expected value, and prints PASS or FAIL, demonstrating how to validate cell contents programmatically in C#.
class Program
{
    static void Main()
    {
        // Path for the temporary workbook used in the demo
        const string workbookPath = "ValidateCells.xlsx";

        try
        {
            // ------------------------------------------------------------
            // 1. Create a workbook and populate cells with test data
            // ------------------------------------------------------------
            Workbook createWb = new Workbook();
            Worksheet sheet = createWb.Worksheets[0];

            // A1 – numeric value (stored as number)
            sheet.Cells["A1"].PutValue(123);

            // A2 – numeric value stored as a string
            sheet.Cells["A2"].PutValue("456");

            // A3 – non‑numeric string
            sheet.Cells["A3"].PutValue("ABC");

            // Save the workbook to disk so we can later reload it
            createWb.Save(workbookPath);
            Console.WriteLine($"Workbook created and saved to \"{Path.GetFullPath(workbookPath)}\".");

            // ------------------------------------------------------------
            // 2. Load the workbook and validate cell contents
            // ------------------------------------------------------------
            Workbook validateWb = new Workbook(workbookPath);
            Worksheet validateSheet = validateWb.Worksheets[0];

            // Expected raw string representations for each cell
            var expectedValues = new Dictionary<string, string>
            {
                { "A1", "123" }, // numeric 123 should be rendered as "123"
                { "A2", "456" }, // string "456" stays "456"
                { "A3", "ABC" }  // string "ABC" stays "ABC"
            };

            Console.WriteLine("\nValidation Results:");
            foreach (var kvp in expectedValues)
            {
                string address = kvp.Key;
                string expected = kvp.Value;

                // Retrieve the cell object
                Cell cell = validateSheet.Cells[address];

                // Get the raw string value exactly as Aspose.Cells presents it.
                // StringValue returns the cell's value formatted as a string without any culture‑specific conversion.
                string actualRaw = cell.StringValue;

                bool isMatch = string.Equals(actualRaw, expected, StringComparison.Ordinal);
                Console.WriteLine($"Cell {address}: Raw=\"{actualRaw}\" | Expected=\"{expected}\" => {(isMatch ? "PASS" : "FAIL")}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
        finally
        {
            // Optional cleanup: delete the temporary workbook file.
            // Uncomment the following line if you want the file removed after execution.
            // if (File.Exists(workbookPath)) File.Delete(workbookPath);
        }
    }
}
