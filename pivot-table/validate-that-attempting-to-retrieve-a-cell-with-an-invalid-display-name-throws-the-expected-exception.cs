// Title: Validate that accessing a cell with an invalid display name throws an exception using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# catch exception for malformed cell reference | What exception does the Cells indexer throw for an invalid cell name in Aspose.Cells | How to test null or empty cell name handling with Aspose.Cells .NET | Validate cell display name format before using Cells indexer in C# | Example of catching CellsException when using an invalid cell address in Aspose.Cells
// Tags: Aspose.Cells invalid cell name exception handling | Cells indexer malformed reference error | C# Aspose.Cells CellsException usage | validate cell display name Aspose.Cells | exception handling for malformed cell address

using System;
using Aspose.Cells;

namespace AsposeCellsCellNameValidation
{
    // The example creates an in‑memory Workbook, iterates a collection of malformed cell display names (empty, null, "A0", "1A", "InvalidCell", "Z-1"), attempts to retrieve each via the Cells indexer, and confirms that Aspose.Cells throws either a CellsException or an ArgumentException, logging pass/fail results.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook (in-memory, no file I/O required)
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Define an invalid display name for a cell.
            // Valid display names follow the pattern like "A1", "B2", etc.
            // Examples of invalid names: empty string, null, "A0", "1A", "InvalidCell", "Z-1"
            string[] invalidNames = { "", null, "A0", "1A", "InvalidCell", "Z-1" };

            foreach (string name in invalidNames)
            {
                try
                {
                    // Attempt to retrieve the cell using the invalid name.
                    // The indexer will throw a CellsException (or ArgumentException) for malformed names.
                    Cell cell = cells[name];

                    // If we reach this line, the library did not throw an exception as expected.
                    Console.WriteLine($"[FAIL] Expected exception was NOT thrown for name \"{name ?? "null"}\". Retrieved cell at row {cell.Row}, column {cell.Column}.");
                }
                catch (CellsException ex)
                {
                    // Aspose.Cells throws CellsException for many cell-related errors.
                    // Verify that the exception message indicates an invalid cell name.
                    Console.WriteLine($"[PASS] CellsException caught for name \"{name ?? "null"}\": {ex.Message}");
                }
                catch (ArgumentException ex)
                {
                    // Some .NET overloads may throw ArgumentException for null or empty strings.
                    Console.WriteLine($"[PASS] ArgumentException caught for name \"{name ?? "null"}\": {ex.Message}");
                }
                catch (Exception ex)
                {
                    // Any other exception type is unexpected.
                    Console.WriteLine($"[FAIL] Unexpected exception type {ex.GetType().Name} for name \"{name ?? "null"}\": {ex.Message}");
                }
            }

            // Keep console window open when run from IDE (optional)
            Console.WriteLine("Validation completed. Press any key to exit.");
            Console.ReadKey();
        }
    }
}
