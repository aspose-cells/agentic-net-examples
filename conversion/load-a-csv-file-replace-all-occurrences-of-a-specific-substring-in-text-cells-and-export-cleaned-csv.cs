// Title: Replace a specific substring in CSV cells and export the cleaned file using Aspose.Cells for .NET (C#)
// Common Searches: C# replace text in CSV cells using Aspose.Cells TxtLoadOptions | How to clean CSV data by substituting strings with Aspose.Cells .NET | Aspose.Cells example for loading CSV, modifying cell values, and saving | Replace all occurrences of a word in a CSV worksheet with Aspose.Cells | Command‑line tool to search and replace strings in CSV via Aspose.Cells
// Tags: CSV substring replacement using Aspose.Cells | Aspose.Cells TxtLoadOptions for CSV parsing | Aspose.Cells TxtSaveOptions for CSV export | iterate over used cells in Aspose.Cells worksheet | string value update in Aspose.Cells cells C# | command line CSV processing Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

// The C# console program validates command‑line arguments, loads a CSV file with TxtLoadOptions (comma separator, quoted fields, no formulas), iterates over all used cells, replaces every occurrence of a specified search string with a replacement string in string‑type cells, creates the output directory if needed, and saves the cleaned data to a new CSV using TxtSaveOptions (UTF‑8, comma separator, active sheet only).
class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length < 4)
        {
            Console.WriteLine("Usage: Program.exe <inputCsv> <outputCsv> <searchString> <replaceString>");
            return;
        }

        string inputCsv = args[0];
        string outputCsv = args[1];
        string searchString = args[2];
        string replaceString = args[3];

        if (!File.Exists(inputCsv))
        {
            Console.WriteLine($"Error: Input file \"{inputCsv}\" does not exist.");
            return;
        }

        try
        {
            // Load CSV with explicit TxtLoadOptions to ensure proper parsing
            TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
            {
                Separator = ',',               // CSV separator
                HasTextQualifier = true,       // Respect quoted fields
                TextQualifier = '\"',
                HasFormula = false             // Treat everything as plain text
            };

            Workbook workbook = new Workbook(inputCsv, loadOptions);
            Worksheet worksheet = workbook.Worksheets[0]; // Assuming single sheet CSV

            // Iterate over all used cells
            Cells cells = worksheet.Cells;
            int maxRow = cells.MaxDataRow;
            int maxCol = cells.MaxDataColumn;

            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = cells[row, col];
                    // Process only string cells
                    if (cell.Type == CellValueType.IsString)
                    {
                        string original = cell.StringValue;
                        if (!string.IsNullOrEmpty(original) && original.Contains(searchString))
                        {
                            string replaced = original.Replace(searchString, replaceString);
                            // Update cell only if a change occurred
                            if (!original.Equals(replaced))
                            {
                                cell.PutValue(replaced);
                            }
                        }
                    }
                }
            }

            // Ensure output directory exists
            string outputDir = Path.GetDirectoryName(outputCsv);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the cleaned data back to CSV
            TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
            {
                Separator = ',',
                Encoding = System.Text.Encoding.UTF8,
                ExportAllSheets = false,   // Export only the active sheet (default for CSV)
                ExportQuotePrefix = false,
                KeepSeparatorsForBlankRow = false,
                TrimLeadingBlankRowAndColumn = true
            };

            workbook.Save(outputCsv, saveOptions);
            Console.WriteLine($"Successfully processed \"{inputCsv}\" and saved cleaned CSV to \"{outputCsv}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.Message);
        }
    }
}
