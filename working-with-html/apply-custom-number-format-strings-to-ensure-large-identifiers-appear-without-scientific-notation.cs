// Title: How to apply a custom number format in Aspose.Cells for .NET to display large identifiers without scientific notation
// Common Searches: Aspose.Cells C# prevent scientific notation for 15‑digit numbers | set custom number format 0 in Excel using Aspose.Cells .NET | display large integer IDs as plain text in Excel with Aspose.Cells | apply text style to cells containing long identifiers in Aspose.Cells | save workbook with custom number format to keep big IDs readable
// Tags: integer display format Aspose.Cells | disable scientific notation Excel .NET | apply text cell style Aspose.Cells | large identifier formatting C# | save workbook with custom format Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsCustomNumberFormat
{
    // The example loads or creates an Excel workbook, writes 15‑digit (and a 19‑digit) identifiers to column A, creates a style with the custom number format "0" to force plain integer display, applies this style to numeric cells and a text style (Number = 49) to string cells, recalculates formulas, and saves the workbook as an XLSX file with the identifiers shown without scientific notation.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the input Excel file (if you have one). If the file does not exist,
                // the program will create a new workbook and populate it with sample data.
                string inputPath = "IdentifiersInput.xlsx";
                string outputPath = "IdentifiersFormatted.xlsx";

                Workbook workbook;
                if (System.IO.File.Exists(inputPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a new workbook with sample large identifiers
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Sample large identifiers (more than 15 digits)
                    long[] identifiers = new long[]
                    {
                        123456789012345,
                        987654321098765,
                        112233445566778,
                        999999999999999,
                        1234567890123456789 // exceeds 64‑bit range, use string
                    };

                    // Write identifiers to column A
                    for (int i = 0; i < identifiers.Length; i++)
                    {
                        // For the last value that exceeds long, write as string to avoid overflow
                        if (i == identifiers.Length - 1)
                        {
                            cells[i, 0].PutValue("1234567890123456789");
                        }
                        else
                        {
                            cells[i, 0].PutValue(identifiers[i]);
                        }
                    }

                    Console.WriteLine("Created sample workbook with large identifiers.");
                }

                // Apply custom number format to the entire column A (index 0)
                Worksheet ws = workbook.Worksheets[0];
                Cells wsCells = ws.Cells;

                // Create a style with custom number format that forces plain display
                Style customStyle = workbook.CreateStyle();
                // "0" forces integer display without scientific notation.
                // If identifiers may contain leading zeros, use "0" as well and set the cell type to Text.
                customStyle.Custom = "0";

                // Apply the style to the used range in column A
                int lastRow = wsCells.MaxDataRow;
                for (int row = 0; row <= lastRow; row++)
                {
                    // If the cell contains a string (e.g., very long identifier), set its style to Text
                    if (wsCells[row, 0].Type == CellValueType.IsString)
                    {
                        Style textStyle = workbook.CreateStyle();
                        textStyle.Number = 49; // Text format
                        wsCells[row, 0].SetStyle(textStyle);
                    }
                    else
                    {
                        wsCells[row, 0].SetStyle(customStyle);
                    }
                }

                // Recalculate formulas (if any) to ensure values are up‑to‑date
                workbook.CalculateFormula();

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\" with custom number format applied.");

                // Optional: display formatted values on console
                Console.WriteLine("\nFormatted values in column A:");
                for (int row = 0; row <= lastRow; row++)
                {
                    Console.WriteLine($"Row {row + 1}: {wsCells[row, 0].StringValue}");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
