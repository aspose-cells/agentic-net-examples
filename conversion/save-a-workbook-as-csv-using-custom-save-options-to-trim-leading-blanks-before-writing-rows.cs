// Title: Export an Aspose.Cells workbook to CSV with leading blank rows and columns trimmed using TxtSaveOptions (C#)
// Common Searches: C# Aspose.Cells export to CSV trim leading blank rows and columns | How to use TxtSaveOptions TrimLeadingBlankRowAndColumn property in Aspose.Cells | Save Excel workbook as CSV without empty rows using Aspose.Cells C# example | Aspose.Cells CSV export custom separator and UTF-8 encoding C# | Remove blank rows and columns when saving workbook to CSV with Aspose.Cells
// Tags: TrimLeadingBlankRowAndColumn CSV save Aspose.Cells | TxtSaveOptions custom separator UTF-8 encoding | remove empty rows columns on CSV save C# | trim blanks on CSV save Aspose.Cells | CSV save options configuration Aspose.Cells C#

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace AsposeCellsCsvTrimExample
{
    // The example creates a workbook, places data starting at cell C4, configures TxtSaveOptions for CSV output with a comma separator, UTF-8 encoding, enables TrimLeadingBlankRowAndColumn to discard initial empty rows and columns, disables KeepSeparatorsForBlankRow, and saves the file as TrimmedOutput.csv.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate the sheet with leading blank rows and columns
                // Row 0-2 are blank, Column 0-1 are blank
                // Actual data starts at row 3, column 2 (C4 in Excel notation)
                cells["C4"].PutValue("Name");
                cells["D4"].PutValue("Age");
                cells["C5"].PutValue("John Doe");
                cells["D5"].PutValue(28);
                cells["C6"].PutValue("Jane Smith");
                cells["D6"].PutValue(34);

                // Configure TxtSaveOptions for CSV output
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    // Use comma as the separator
                    Separator = ',',
                    // Ensure UTF-8 encoding
                    Encoding = Encoding.UTF8,
                    // Trim leading blank rows and columns before writing data
                    TrimLeadingBlankRowAndColumn = true,
                    // Optional: do not keep separators for completely blank rows
                    KeepSeparatorsForBlankRow = false
                };

                // Define output path
                string outputPath = Path.Combine(Environment.CurrentDirectory, "TrimmedOutput.csv");

                // Save the workbook as CSV with the custom options
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook successfully saved to '{outputPath}' with leading blanks trimmed.");
                Console.WriteLine("File content:");
                Console.WriteLine(File.ReadAllText(outputPath));
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
