using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace CellContentValidator
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Creates a workbook (or loads an existing one), writes known numeric strings,
        /// reads the raw string values from the cells and validates them against the expected values.
        /// All validation results are printed to the console. Any mismatch throws an exception
        /// so that failures are not hidden.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. OPTIONAL: Apply a license if you have one.
                // -----------------------------------------------------------------
                // var license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                // -----------------------------------------------------------------
                // 2. Prepare a workbook.
                //    If an input file named "input.xlsx" exists in the executable folder,
                //    it will be loaded; otherwise a new workbook is created.
                // -----------------------------------------------------------------
                const string inputPath = "input.xlsx";
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"File \"{inputPath}\" not found. Creating a new workbook.");
                    workbook = new Workbook();
                }

                // -----------------------------------------------------------------
                // 3. Populate test data – raw numeric strings (not numbers).
                //    This is done regardless of whether the workbook was loaded or created
                //    to guarantee the expected content.
                // -----------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Cells["A1"].PutValue("123");      // integer as string
                sheet.Cells["A2"].PutValue("045");      // leading zero
                sheet.Cells["A3"].PutValue("0.5");      // decimal
                sheet.Cells["A4"].PutValue("-99");      // negative integer
                sheet.Cells["A5"].PutValue("1.23E3");   // scientific notation as string

                // Save (or overwrite) the workbook so the user can inspect it later
                workbook.Save(inputPath);
                Console.WriteLine($"Test workbook saved as \"{inputPath}\".");

                // -----------------------------------------------------------------
                // 4. Define the expected raw string values for each cell.
                //    The dictionary key is the cell name (e.g., "A1").
                // -----------------------------------------------------------------
                var expectedValues = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                {
                    { "A1", "123" },
                    { "A2", "045" },
                    { "A3", "0.5" },
                    { "A4", "-99" },
                    { "A5", "1.23E3" }
                };

                // -----------------------------------------------------------------
                // 5. Validate each cell.
                // -----------------------------------------------------------------
                Worksheet ws = workbook.Worksheets[0];
                bool anyFailure = false;

                foreach (var kvp in expectedValues)
                {
                    string cellName = kvp.Key;
                    string expected = kvp.Value;

                    // Retrieve the cell object
                    Cell cell = ws.Cells[cellName];

                    // Get the raw string value exactly as stored in the cell.
                    // Using the Value property preserves the original type; if it's a string we cast,
                    // otherwise we convert the value to its invariant string representation.
                    string actual;
                    if (cell.Value is string s)
                    {
                        actual = s;
                    }
                    else
                    {
                        actual = Convert.ToString(cell.Value, System.Globalization.CultureInfo.InvariantCulture);
                    }

                    // Comparison is case‑sensitive because numeric strings are case‑insensitive,
                    // but we keep it strict to surface any unexpected differences.
                    if (actual != expected)
                    {
                        anyFailure = true;
                        Console.WriteLine($"[FAIL] Cell {cellName}: expected \"{expected}\", but got \"{actual}\".");
                    }
                    else
                    {
                        Console.WriteLine($"[PASS] Cell {cellName}: value matches expected \"{expected}\".");
                    }
                }

                // -----------------------------------------------------------------
                // 6. Report overall result.
                // -----------------------------------------------------------------
                if (anyFailure)
                {
                    Console.WriteLine("Validation completed with failures. See messages above.");
                    throw new InvalidOperationException("One or more cell values did not match the expected strings.");
                }
                else
                {
                    Console.WriteLine("All cell values matched the expected strings.");
                }
            }
            catch (Exception ex)
            {
                // Any unexpected exception is written to the console and the process exits with error code.
                Console.WriteLine($"ERROR: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}