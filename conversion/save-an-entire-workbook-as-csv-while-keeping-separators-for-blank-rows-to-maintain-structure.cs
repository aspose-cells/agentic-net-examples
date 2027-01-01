// Title: Saving an Aspose.Cells workbook to CSV in C# while preserving blank rows
// Common Searches: Aspose.Cells C# export workbook to CSV keep empty rows | TxtSaveOptions KeepSeparatorsForBlankRow example in C# | How to retain blank rows when converting Excel to CSV with Aspose.Cells | C# save Excel file as CSV without trimming trailing blank cells using Aspose | CSV export with commas and preserved row separators using Aspose.Cells
// Tags: Aspose.Cells TxtSaveOptions CSV export | preserve empty rows CSV Aspose.Cells | KeepSeparatorsForBlankRow C# | TrimTailingBlankCells false Aspose.Cells | C# export workbook to CSV with separators

using System;
using System.IO;
using Aspose.Cells;

namespace SaveWorkbookAsCsvWithBlankRows
{
    // The example creates a workbook, inserts data rows interleaved with blank rows, configures TxtSaveOptions to use a comma separator, enables KeepSeparatorsForBlankRow, disables TrimTailingBlankCells, and saves the workbook as a UTF‑8 CSV file, preserving the empty rows in the output.
    class Program
    {
        static void Main(string[] args)
        {
            // Define paths
            string outputCsvPath = Path.Combine(Directory.GetCurrentDirectory(), "output.csv");

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate the worksheet with data and intentional blank rows
                // Row 0
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["C1"].PutValue("Score");

                // Row 1 (data)
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alice");
                sheet.Cells["C2"].PutValue(85);

                // Row 2 (blank row – keep separators)
                // No values are set; the row remains empty

                // Row 3 (data)
                sheet.Cells["A4"].PutValue(2);
                sheet.Cells["B4"].PutValue("Bob");
                sheet.Cells["C4"].PutValue(92);

                // Row 4 (blank row – keep separators)
                // No values are set

                // Row 5 (data)
                sheet.Cells["A6"].PutValue(3);
                sheet.Cells["B6"].PutValue("Charlie");
                sheet.Cells["C6"].PutValue(78);

                // 3. Configure TxtSaveOptions to export as CSV
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    // Use comma as the separator (standard CSV)
                    Separator = ',',
                    // Ensure that blank rows are represented by separator characters
                    KeepSeparatorsForBlankRow = true,
                    // Optional: keep trailing empty cells in a row
                    TrimTailingBlankCells = false,
                    // Preserve encoding (UTF-8 is safe for most scenarios)
                    Encoding = System.Text.Encoding.UTF8
                };

                // 4. Save the workbook as CSV
                workbook.Save(outputCsvPath, saveOptions);
                Console.WriteLine($"Workbook successfully saved to CSV at: {outputCsvPath}");

                // 5. Display the resulting CSV content to verify blank rows are kept
                Console.WriteLine("\n--- CSV Content ---");
                string csvContent = File.ReadAllText(outputCsvPath);
                Console.WriteLine(csvContent);
                Console.WriteLine("--- End of CSV ---");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.Error.WriteLine("An error occurred while saving the workbook as CSV:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
