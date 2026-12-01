// Title: Convert string cells to numeric values in range A1:C10 and verify cell types using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# convert string cells to numbers in a specific range | Parse numeric strings and replace with double values in Excel using Aspose.Cells | Verify cell data type after converting string to numeric with Aspose.Cells .NET | Trim and parse numeric strings in range A1:C10 using Aspose.Cells example | Save workbook after converting string numbers to numeric values with Aspose.Cells
// Tags: numeric string parsing Aspose.Cells C# | range A1:C10 cell conversion Aspose.Cells | cell type checking Aspose.Cells .NET | invariant culture double conversion Aspose.Cells | export workbook to Xlsx Aspose.Cells

using System;
using System.Globalization;
using Aspose.Cells;

// This C# example creates a workbook, fills cells A1:C10 with mixed data, trims and parses string cells using invariant culture, replaces parsable strings with their double values, prints each cell's address, type, and value for verification, and saves the result as ConvertedNumericStrings.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate the range A1:C10 with mixed data (numeric strings, actual numbers, and text)
            string[,] sampleData = new string[10, 3]
            {
                { "123", "45.67", "Hello" },
                { "00100", "3.1415", "World" },
                { "ABC", "200", "300" },
                { "0", "-12.5", "Test" },
                { "9999", "NaN", "500" },
                { "12e3", "7.89", "Data" },
                { "   42   ", "8.0", "Sample" },
                { "1,234", "5.5", "Info" },
                { "0.001", "1000", "Check" },
                { "Infinity", "-0", "End" }
            };

            for (int row = 0; row < 10; row++)
            {
                for (int col = 0; col < 3; col++)
                {
                    // Put the raw string into the cell
                    worksheet.Cells[row, col].PutValue(sampleData[row, col]);
                }
            }

            // Define the target range A1:C10 using the Cells collection
            Aspose.Cells.Range targetRange = worksheet.Cells.CreateRange("A1:C10");

            // Convert numeric strings to actual numeric values
            for (int i = 0; i < targetRange.RowCount; i++)
            {
                for (int j = 0; j < targetRange.ColumnCount; j++)
                {
                    Cell cell = targetRange[i, j];

                    // Process only string cells
                    if (cell.Type == CellValueType.IsString)
                    {
                        string raw = cell.StringValue.Trim();

                        // Try to parse using invariant culture (handles decimal point)
                        if (double.TryParse(raw,
                                            NumberStyles.Any,
                                            CultureInfo.InvariantCulture,
                                            out double numeric))
                        {
                            // Replace the string with the numeric value
                            cell.PutValue(numeric);
                        }
                    }
                }
            }

            // Verify conversion and output results
            Console.WriteLine("Verification of cells after conversion (A1:C10):");
            for (int i = 0; i < targetRange.RowCount; i++)
            {
                for (int j = 0; j < targetRange.ColumnCount; j++)
                {
                    Cell cell = targetRange[i, j];
                    string address = cell.Name; // e.g., "A1"
                    string typeDesc = cell.Type.ToString(); // IsNumeric, IsString, etc.
                    string valueDesc = cell.Type == CellValueType.IsNumeric
                                       ? cell.DoubleValue.ToString(CultureInfo.InvariantCulture)
                                       : cell.StringValue;

                    Console.WriteLine($"{address}: Type={typeDesc}, Value={valueDesc}");
                }
            }

            // Save the workbook to verify visually if needed
            string outputPath = "ConvertedNumericStrings.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
