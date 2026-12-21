// Title: Read a formatted Excel cell, replace {{Name}} and other placeholders, and write the updated string back using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells read cell display text and replace custom placeholders | replace {{Name}} token in Excel cell B2 with Aspose.Cells without changing cell type | how to use Cell.StringValue and PutValue to update formatted string in Aspose.Cells | dictionary based placeholder replacement in an Excel workbook using Aspose.Cells for .NET | save modified workbook to a new file after updating cell text with Aspose.Cells C#
// Tags: read cell formatted string Aspose.Cells | replace placeholder tokens in Excel cell C# | write string back to cell without conversion Aspose.Cells | dictionary driven token substitution Aspose.Cells | save workbook as new XLSX file Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPlaceholderReplace
{
    // The example loads an input XLSX file with Aspose.Cells, reads the displayed text of a target cell (e.g., B2) using Cell.StringValue, replaces placeholders such as {{Name}}, {{Date}}, and {{Amount}} via a case‑insensitive dictionary, writes the modified text back to the same cell with PutValue (conversion disabled to keep it as plain text), and saves the workbook as a new XLSX file, handling missing files and runtime errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks.
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet (you can change the index or name as needed).
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Define the cell address you want to process.
                // Example: cell "B2". Change as required.
                const string targetCellName = "B2";

                // Get the cell.
                Cell cell = cells[targetCellName];

                // Retrieve the formatted (display) string of the cell.
                // Cell.StringValue returns the string representation respecting the cell's style/format.
                string originalFormattedString = cell.StringValue;

                Console.WriteLine($"Original formatted value in {targetCellName}: \"{originalFormattedString}\"");

                // Example placeholder tokens and their replacement values.
                // In a real scenario these could come from a dictionary, database, etc.
                var replacements = new System.Collections.Generic.Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                {
                    { "{{Name}}", "John Doe" },
                    { "{{Date}}", DateTime.Today.ToString("yyyy-MM-dd") },
                    { "{{Amount}}", "1234.56" }
                };

                // Perform the replacements.
                string updatedString = originalFormattedString;
                foreach (var kvp in replacements)
                {
                    if (updatedString.Contains(kvp.Key))
                    {
                        updatedString = updatedString.Replace(kvp.Key, kvp.Value);
                    }
                }

                Console.WriteLine($"Updated string to be written back: \"{updatedString}\"");

                // Write the updated string back to the same cell.
                // PutValue(string, bool, bool):
                //   - stringValue: the new value.
                //   - isConverted: true if Aspose.Cells should try to convert the string to a native type (e.g., number, date).
                //   - setStyle: true if the cell's number format should be updated when conversion occurs.
                // Here we set isConverted = false because we want to keep the cell as a plain string.
                cell.PutValue(updatedString, false, false);

                // Save the workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
