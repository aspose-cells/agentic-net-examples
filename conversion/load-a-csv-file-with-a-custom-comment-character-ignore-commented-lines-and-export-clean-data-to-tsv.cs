// Title: Read a CSV file with a custom comment marker, delete commented rows, and save the cleaned data as a TSV file using Aspose.Cells for .NET
// Common Searches: how to load a CSV with Aspose.Cells and skip lines that start with # in C# | remove comment rows from a CSV before converting to TSV using Aspose.Cells .NET | Aspose.Cells TxtLoadOptions set custom comment character example C# | export cleaned CSV data to a tab‑delimited file with Aspose.Cells in C# | C# code to delete rows based on first cell value when processing CSV with Aspose.Cells
// Tags: Aspose.Cells TxtLoadOptions CSV comment handling | Aspose.Cells delete rows by cell value | Aspose.Cells CSV to TSV conversion .NET | Aspose.Cells TxtSaveOptions TSV export | C# remove commented lines from CSV using Aspose.Cells | Aspose.Cells workbook row cleanup before save

using System;
using System.IO;
using Aspose.Cells;

namespace CsvToTsvConverter
{
    // The example validates command‑line arguments, loads a CSV file with TxtLoadOptions (comma separator, double‑quote qualifier), iterates from the last row upward deleting any row whose first cell begins with the custom comment character '#', and then saves the remaining data as a tab‑delimited TSV file using TxtSaveOptions, creating the output directory if necessary and reporting the final row and column counts.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // Validate arguments
                // -----------------------------------------------------------------
                if (args == null || args.Length == 0)
                {
                    Console.WriteLine("Usage: CsvToTsvConverter <inputCsvPath> [outputTsvPath]");
                    return;
                }

                string inputCsvPath = args[0];
                if (!File.Exists(inputCsvPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputCsvPath}\" does not exist.");
                    return;
                }

                string outputTsvPath = args.Length > 1
                    ? args[1]
                    : Path.Combine(Path.GetDirectoryName(inputCsvPath) ?? Environment.CurrentDirectory,
                                   "output.tsv");

                // -----------------------------------------------------------------
                // Configure load options for standard CSV
                // -----------------------------------------------------------------
                TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
                {
                    Separator = ',',                     // Standard CSV separator
                    SeparatorString = ",",
                    HasTextQualifier = true,            // Respect quoted fields
                    TextQualifier = '\"',               // Standard double‑quote qualifier
                    TreatConsecutiveDelimitersAsOne = true
                };

                // -----------------------------------------------------------------
                // Load the CSV into a workbook
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(inputCsvPath, loadOptions);
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // Remove rows that start with the custom comment character '#'
                // -----------------------------------------------------------------
                for (int row = sheet.Cells.MaxDataRow; row >= 0; row--)
                {
                    string firstCell = sheet.Cells[row, 0].StringValue?.TrimStart();
                    if (!string.IsNullOrEmpty(firstCell) && firstCell.StartsWith("#"))
                    {
                        sheet.Cells.DeleteRows(row, 1);
                    }
                }

                Console.WriteLine($"Loaded {sheet.Cells.MaxDataRow + 1} rows and {sheet.Cells.MaxDataColumn + 1} columns after comment removal.");

                // -----------------------------------------------------------------
                // Configure save options for TSV (tab‑delimited)
                // -----------------------------------------------------------------
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Tsv)
                {
                    Separator = '\t',
                    SeparatorString = "\t",
                    // Use the modern QuoteType property instead of the obsolete AlwaysQuoted
                    QuoteType = TxtValueQuoteType.Normal,
                    KeepSeparatorsForBlankRow = false
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputTsvPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // -----------------------------------------------------------------
                // Save the workbook as TSV
                // -----------------------------------------------------------------
                workbook.Save(outputTsvPath, saveOptions);
                Console.WriteLine($"Successfully saved cleaned data to \"{outputTsvPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
