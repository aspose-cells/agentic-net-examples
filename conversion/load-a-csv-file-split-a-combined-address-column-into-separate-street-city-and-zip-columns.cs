// Title: Split a combined address column into Street, City, and Zip fields in a CSV using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# split address column into separate street, city, zip columns | How to parse a combined address string from a CSV with Aspose.Cells .NET | Insert new columns after an existing column in a CSV workbook using Aspose.Cells | Save an edited CSV after column manipulation with Aspose.Cells TxtSaveOptions | C# program to load a CSV, split address field, and export the updated file using Aspose.Cells
// Tags: Aspose.Cells CSV column insertion | TxtLoadOptions CSV parsing Aspose.Cells | InsertColumns method Aspose.Cells | TxtSaveOptions CSV export Aspose.Cells | C# split combined address Aspose.Cells | separate street city zip columns Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AddressSplitter
{
    // This example demonstrates how to load a CSV file with Aspose.Cells TxtLoadOptions, insert three new columns after the original address column, split each combined address string (formatted as "Street, City, Zip") into separate Street, City, and Zip values, write the split data into the new columns, and save the modified workbook back to CSV using TxtSaveOptions, while handling file validation and directory creation.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Default file names in the executable directory
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                inputPath = Path.Combine(exeDir, "input.csv");
                outputPath = Path.Combine(exeDir, "output.csv");
                Console.WriteLine("Usage: AddressSplitter.exe <inputCsvPath> <outputCsvPath>");
                Console.WriteLine($"No arguments supplied – using default files:");
                Console.WriteLine($"  Input : {inputPath}");
                Console.WriteLine($"  Output: {outputPath}");
            }

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            // Ensure output directory exists
            try
            {
                string outDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }
            }
            catch (Exception dirEx)
            {
                Console.Error.WriteLine("Failed to create output directory:");
                Console.Error.WriteLine(dirEx.Message);
                return;
            }

            try
            {
                // Load CSV using TxtLoadOptions to ensure proper parsing
                TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
                {
                    Separator = ',',               // CSV separator
                    HasTextQualifier = true,      // Handles quoted fields
                    TextQualifier = '\"',
                    TreatConsecutiveDelimitersAsOne = false,
                    ConvertNumericData = true,
                    ConvertDateTimeData = true
                };

                Workbook workbook = new Workbook(inputPath, loadOptions);
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Assume the combined address is in the first column (A / index 0)
                const int addressColIndex = 0;

                // Insert three new columns after the address column for Street, City, Zip
                // Using InsertColumns which accepts (columnIndex, numberOfColumns)
                cells.InsertColumns(addressColIndex + 1, 3);

                // Set header names (if a header row exists, replace its values)
                cells[0, addressColIndex + 1].PutValue("Street");
                cells[0, addressColIndex + 2].PutValue("City");
                cells[0, addressColIndex + 3].PutValue("Zip");

                // Process each row starting from the second row (row index 1) to skip header
                int maxRow = cells.MaxDataRow;
                for (int row = 1; row <= maxRow; row++)
                {
                    string combined = cells[row, addressColIndex].StringValue?.Trim();
                    if (string.IsNullOrEmpty(combined))
                    {
                        // Empty address – leave new columns blank
                        continue;
                    }

                    // Expected format: "Street, City, Zip"
                    string[] parts = combined.Split(new[] { ',' }, StringSplitOptions.None);

                    // Trim whitespace from each part
                    for (int i = 0; i < parts.Length; i++)
                    {
                        parts[i] = parts[i].Trim();
                    }

                    // Populate new columns safely (missing parts become empty)
                    if (parts.Length > 0) cells[row, addressColIndex + 1].PutValue(parts[0]); // Street
                    if (parts.Length > 1) cells[row, addressColIndex + 2].PutValue(parts[1]); // City
                    if (parts.Length > 2) cells[row, addressColIndex + 3].PutValue(parts[2]); // Zip
                }

                // Save the modified workbook back to CSV
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    Separator = ',',
                    SeparatorString = ",",
                    Encoding = System.Text.Encoding.UTF8,
                    ExportAllSheets = false,
                    ExportQuotePrefix = false,
                    KeepSeparatorsForBlankRow = false,
                    TrimLeadingBlankRowAndColumn = true,
                    TrimTailingBlankCells = true
                };

                workbook.Save(outputPath, saveOptions);
                Console.WriteLine($"Successfully processed '{inputPath}' and saved result to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
