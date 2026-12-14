// Title: Open a password‑protected .xlsx file and enumerate its pivot tables using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells load encrypted Excel workbook with password | read pivot tables from a protected .xlsx using Aspose.Cells LoadOptions | enumerate PivotTableCollection in a password‑protected workbook with Aspose.Cells | retrieve row, column, and data fields of pivot tables in a secured Excel file using C# | Aspose.Cells example for accessing pivot tables in an encrypted workbook
// Tags: Aspose.Cells LoadOptions password | open encrypted .xlsx Aspose.Cells | read pivot tables Aspose.Cells | enumerate PivotTableCollection C# | list pivot table fields Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The sample verifies the presence of an encrypted Excel file, creates a LoadOptions object with the required password, and loads the workbook via Aspose.Cells. It then iterates through each worksheet, accesses the PivotTableCollection, and prints each pivot table's name along with its row, column, and data field details, handling any exceptions that may arise.
class Program
{
    static void Main(string[] args)
    {
        // Path to the encrypted Excel file
        const string filePath = "encrypted.xlsx";

        // Password used to encrypt the workbook
        const string password = "myPassword";

        // Verify that the file exists before attempting to load it
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: File not found at '{Path.GetFullPath(filePath)}'");
            return;
        }

        try
        {
            // Configure load options with the password
            var loadOptions = new LoadOptions(LoadFormat.Xlsx) { Password = password };

            // Load the encrypted workbook
            var workbook = new Workbook(filePath, loadOptions);

            // Indicate whether the workbook is encrypted (should be true)
            Console.WriteLine($"Workbook IsEncrypted: {workbook.Settings.IsEncrypted}");

            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Console.WriteLine($"\nWorksheet: {sheet.Name}");

                // Access the collection of pivot tables on the current worksheet
                PivotTableCollection pivotTables = sheet.PivotTables;

                if (pivotTables == null || pivotTables.Count == 0)
                {
                    Console.WriteLine("  No pivot tables found on this sheet.");
                    continue;
                }

                // Enumerate each pivot table
                for (int i = 0; i < pivotTables.Count; i++)
                {
                    try
                    {
                        PivotTable pivot = pivotTables[i];

                        Console.WriteLine($"  Pivot Table #{i + 1}");
                        Console.WriteLine($"    Name : {pivot.Name}");

                        // The following properties may not be available in all versions.
                        // If needed, replace with the correct property names for your Aspose.Cells version.

                        // List row fields
                        if (pivot.RowFields.Count > 0)
                        {
                            Console.WriteLine("    Row Fields:");
                            foreach (PivotField field in pivot.RowFields)
                            {
                                Console.WriteLine($"      - {field.Name}");
                            }
                        }

                        // List column fields
                        if (pivot.ColumnFields.Count > 0)
                        {
                            Console.WriteLine("    Column Fields:");
                            foreach (PivotField field in pivot.ColumnFields)
                            {
                                Console.WriteLine($"      - {field.Name}");
                            }
                        }

                        // List data fields
                        if (pivot.DataFields.Count > 0)
                        {
                            Console.WriteLine("    Data Fields:");
                            foreach (PivotField field in pivot.DataFields)
                            {
                                Console.WriteLine($"      - {field.Name}");
                            }
                        }

                        Console.WriteLine($"    Row Fields Count    : {pivot.RowFields.Count}");
                        Console.WriteLine($"    Column Fields Count : {pivot.ColumnFields.Count}");
                        Console.WriteLine($"    Data Fields Count   : {pivot.DataFields.Count}");
                    }
                    catch (Exception exPivot)
                    {
                        Console.WriteLine($"    Error processing pivot table #{i + 1}: {exPivot.Message}");
                    }
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            Console.WriteLine($"Stack Trace: {ex.StackTrace}");
        }
    }
}
