// Title: Export an Aspose.Cells workbook to CSV in C# while preserving delimiters for blank rows using TxtSaveOptions
// Common Searches: C# Aspose.Cells export to CSV keep commas for empty rows | how to preserve blank row separators when saving workbook as CSV with Aspose.Cells | TxtSaveOptions KeepSeparatorsForBlankRow example in .NET | Aspose.Cells CSV export blank rows delimiter setting | save active worksheet as CSV with custom separator in C#
// Tags: Aspose.Cells TxtSaveOptions CSV export | preserve blank row delimiters CSV | KeepSeparatorsForBlankRow C# | custom CSV separator Aspose.Cells | export active worksheet to CSV Aspose

using System;
using System.IO;
using Aspose.Cells;

// The sample creates a workbook, adds data with intentional blank rows, configures TxtSaveOptions (CSV format, comma separator, KeepSeparatorsForBlankRow = true, ExportAllSheets = false, UTF‑8 encoding) and saves the active sheet as a CSV file while retaining delimiter characters for empty rows.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a workbook and populate it with data that includes
            //    intentional blank rows.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Header row
            cells["A1"].PutValue("ID");
            cells["B1"].PutValue("Name");
            cells["C1"].PutValue("Score");

            // First data row
            cells["A2"].PutValue(1);
            cells["B2"].PutValue("Alice");
            cells["C2"].PutValue(85);

            // Row 3 is intentionally left blank (all cells empty)

            // Second data row (row 4)
            cells["A4"].PutValue(2);
            cells["B4"].PutValue("Bob");
            cells["C4"].PutValue(92);

            // Row 5 is another blank row

            // Third data row (row 6)
            cells["A6"].PutValue(3);
            cells["B6"].PutValue("Charlie");
            cells["C6"].PutValue(78);

            // ------------------------------------------------------------
            // 2. Configure TxtSaveOptions to export as CSV while preserving
            //    separators for blank rows.
            // ------------------------------------------------------------
            TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
            {
                Separator = ',',                     // Use comma as delimiter
                KeepSeparatorsForBlankRow = true,   // Preserve delimiters on empty rows
                ExportAllSheets = false,            // Export only the active sheet
                Encoding = System.Text.Encoding.UTF8
            };

            string outputFile = "output.csv";

            // ------------------------------------------------------------
            // 3. Save the workbook as CSV using the custom options.
            // ------------------------------------------------------------
            workbook.Save(outputFile, saveOptions);

            Console.WriteLine($"Workbook successfully saved to '{outputFile}'.");
            Console.WriteLine("----- File Content -----");
            Console.WriteLine(File.ReadAllText(outputFile));
        }
        catch (Exception ex)
        {
            // Explicitly report any failure; do not hide errors.
            Console.Error.WriteLine("Error during CSV export: " + ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
