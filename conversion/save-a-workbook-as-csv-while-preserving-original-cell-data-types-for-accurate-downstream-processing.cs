// Title: Save an Aspose.Cells workbook as CSV while preserving original cell data types using TxtSaveOptions in C#
// Common Searches: C# Aspose.Cells export worksheet to CSV without converting numbers to text | How to keep date and boolean types when saving Excel as CSV with Aspose.Cells | Round‑trip CSV with Aspose.Cells preserving numeric and datetime values | Use CellValueFormatStrategy.None to write raw cell values to CSV in Aspose.Cells | Load CSV into Aspose.Cells and automatically convert numeric strings back to numbers
// Tags: Aspose.Cells CSV export raw values | TxtSaveOptions FormatStrategy None example | preserve cell data types during CSV export | Csv round‑trip numeric datetime conversion Aspose.Cells | C# Aspose.Cells load CSV with TxtLoadOptions

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace SaveWorkbookAsCsvPreserveTypes
{
    // The sample creates a workbook containing text, integer, double, DateTime, Boolean, and a formula, calculates the formula, and then saves the active sheet as a CSV file using TxtSaveOptions with FormatStrategy set to None so raw underlying values are written. It reloads the CSV with TxtLoadOptions that convert numeric and DateTime strings back to their native types, and prints each cell's value and detected CellValueType to confirm that the original data types are retained after the round‑trip.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook with a variety of data types
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Text
                cells["A1"].PutValue("Text Example");

                // Integer
                cells["A2"].PutValue(12345);

                // Double
                cells["A3"].PutValue(12345.6789);

                // DateTime
                cells["A4"].PutValue(new DateTime(2023, 12, 31, 15, 30, 0));

                // Boolean
                cells["A5"].PutValue(true);

                // Formula (will be calculated)
                cells["A6"].Formula = "=SUM(A2:A3)";

                // Calculate formulas so that the result is stored in the cell
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 2. Configure TxtSaveOptions to export raw values (preserve types)
                // -----------------------------------------------------------------
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    Separator = ',',                     // Use comma as CSV delimiter
                    Encoding = Encoding.UTF8,            // UTF‑8 encoding
                    FormatStrategy = CellValueFormatStrategy.None, // Export raw underlying values
                    ExportAllSheets = false,             // Export only the active sheet (default behavior)
                    ExportQuotePrefix = false,           // Do not export leading quote prefix
                    KeepSeparatorsForBlankRow = false    // No extra separators for blank rows
                };

                string csvPath = "SampleOutput.csv";

                // Save workbook as CSV
                workbook.Save(csvPath, saveOptions);
                Console.WriteLine($"Workbook saved as CSV to '{Path.GetFullPath(csvPath)}'.");

                // -----------------------------------------------------------------
                // 3. Load the CSV back with TxtLoadOptions that mirrors the save settings
                // -----------------------------------------------------------------
                if (!File.Exists(csvPath))
                {
                    Console.WriteLine($"Error: CSV file '{csvPath}' was not found.");
                    return;
                }

                TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
                {
                    Separator = ',',
                    ConvertNumericData = true,   // Convert numeric strings back to numbers
                    ConvertDateTimeData = true, // Convert date strings back to DateTime
                    HasFormula = false,          // Formulas are not stored in CSV, treat as plain text
                    Encoding = Encoding.UTF8
                };

                Workbook loadedWorkbook = new Workbook(csvPath, loadOptions);
                Worksheet loadedSheet = loadedWorkbook.Worksheets[0];
                Cells loadedCells = loadedSheet.Cells;

                // -----------------------------------------------------------------
                // 4. Verify that the cell data types are preserved after round‑trip
                // -----------------------------------------------------------------
                Console.WriteLine("\n--- Verification of loaded cell types ---");
                PrintCellInfo(loadedCells, "A1"); // Text
                PrintCellInfo(loadedCells, "A2"); // Integer
                PrintCellInfo(loadedCells, "A3"); // Double
                PrintCellInfo(loadedCells, "A4"); // DateTime
                PrintCellInfo(loadedCells, "A5"); // Boolean
                PrintCellInfo(loadedCells, "A6"); // Formula result (numeric)

                // -----------------------------------------------------------------
                // 5. Clean up (optional)
                // -----------------------------------------------------------------
                // File.Delete(csvPath); // Uncomment to delete the CSV after verification
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static void PrintCellInfo(Cells cells, string address)
        {
            try
            {
                var cell = cells[address];
                string typeName = cell.Type.ToString(); // CellValueType enum

                string valueRepresentation = cell.Type switch
                {
                    CellValueType.IsString => cell.StringValue,
                    CellValueType.IsNumeric => cell.DoubleValue.ToString(),
                    CellValueType.IsDateTime => cell.DateTimeValue.ToString("o"),
                    CellValueType.IsBool => cell.BoolValue.ToString(),
                    _ => cell.Value?.ToString() ?? "null"
                };

                Console.WriteLine($"{address}: Value = {valueRepresentation}, Type = {typeName}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to read cell {address}: {ex.Message}");
            }
        }
    }
}
