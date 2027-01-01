// Title: Convert a folder of CSV files with a custom delimiter to XLSX using Aspose.Cells in C#
// Common Searches: C# code to batch convert CSV files with semicolon delimiter to Excel using Aspose.Cells | How to load pipe‑delimited CSV into an Aspose.Cells workbook and save as .xlsx | Aspose.Cells TxtLoadOptions example for custom separator when processing multiple CSV files | Automate conversion of all CSV files in a directory to XLSX in .NET | Command‑line tool for converting CSV to Excel with a custom delimiter using Aspose.Cells
// Tags: bulk csv to xlsx conversion Aspose.Cells | custom delimiter TxtLoadOptions C# | load csv with custom separator Aspose.Cells | save workbook as xlsx Aspose.Cells | process multiple csv files .net

using System;
using System.IO;
using Aspose.Cells;

// The sample validates input and output folders, enumerates every *.csv file in the source directory, creates a TxtLoadOptions object with a user‑specified delimiter, loads each CSV into an Aspose.Cells Workbook, and saves the workbook as an .xlsx file in the target folder, logging progress and handling errors.
class Program
{
    /// <param name="args">
    /// args[0] - Input directory containing CSV files.
    /// args[1] - Output directory where XLSX files will be saved.
    /// args[2] - Custom delimiter character (e.g., ';' or '|').
    /// </param>
    static void Main(string[] args)
    {
        if (args.Length < 3)
        {
            Console.WriteLine("Usage: Program <inputDir> <outputDir> <delimiter>");
            return;
        }

        string inputDir = args[0];
        string outputDir = args[1];
        char delimiter = args[2][0]; // take first character as delimiter

        if (!Directory.Exists(inputDir))
        {
            Console.WriteLine($"Input directory does not exist: {inputDir}");
            return;
        }

        if (!Directory.Exists(outputDir))
        {
            try
            {
                Directory.CreateDirectory(outputDir);
                Console.WriteLine($"Created output directory: {outputDir}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create output directory: {ex.Message}");
                return;
            }
        }

        string[] csvFiles = Directory.GetFiles(inputDir, "*.csv", SearchOption.TopDirectoryOnly);
        if (csvFiles.Length == 0)
        {
            Console.WriteLine("No CSV files found in the input directory.");
            return;
        }

        Console.WriteLine($"Found {csvFiles.Length} CSV file(s). Starting conversion...");

        foreach (string csvPath in csvFiles)
        {
            try
            {
                // Prepare load options with the custom delimiter
                TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
                {
                    Separator = delimiter,
                    SeparatorString = delimiter.ToString(),
                    // Optional: treat consecutive delimiters as one if needed
                    TreatConsecutiveDelimitersAsOne = false,
                    // Preserve text qualifiers if the CSV uses them
                    HasTextQualifier = true,
                    TextQualifier = '\"',
                    // Keep default parsing behavior for numbers/dates
                    ConvertNumericData = true,
                    ConvertDateTimeData = true
                };

                // Load the CSV file into a workbook
                Workbook workbook = new Workbook(csvPath, loadOptions);

                // Build output file name (same base name, .xlsx extension)
                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(csvPath);
                string xlsxPath = Path.Combine(outputDir, fileNameWithoutExt + ".xlsx");

                // Save as XLSX
                workbook.Save(xlsxPath, SaveFormat.Xlsx);

                Console.WriteLine($"Converted: {Path.GetFileName(csvPath)} -> {Path.GetFileName(xlsxPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing file '{csvPath}': {ex.Message}");
            }
        }

        Console.WriteLine("Batch conversion completed.");
    }
}
