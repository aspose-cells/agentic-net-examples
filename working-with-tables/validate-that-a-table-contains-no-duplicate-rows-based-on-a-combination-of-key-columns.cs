using System;
using System.Data;
using System.Collections.Generic;
using System.Linq;
using System.IO;
using Aspose.Cells;

namespace DuplicateRowValidator
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expected arguments:
        ///   1. Path to the Excel workbook (e.g., "C:\Data\Sample.xlsx")
        ///   2. Comma‑separated list of key column names that define a unique row (e.g., "OrderID,ProductID")
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: DuplicateRowValidator <ExcelFilePath> <KeyColumn1,KeyColumn2,...>");
                    return;
                }

                string excelPath = args[0];
                string[] keyColumns = args[1]
                    .Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                    .Select(c => c.Trim())
                    .ToArray();

                // Ensure the file exists before attempting to load it
                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Error: The file \"{excelPath}\" does not exist.");
                    return;
                }

                // Load workbook
                Workbook workbook = new Workbook(excelPath);
                Worksheet worksheet = workbook.Worksheets[0]; // Use the first worksheet

                // Determine the used range
                int totalRows = worksheet.Cells.MaxDataRow + 1;      // zero‑based index + 1
                int totalColumns = worksheet.Cells.MaxDataColumn + 1;

                // Export worksheet data to a DataTable (first row contains column headers)
                DataTable dataTable;
                try
                {
                    dataTable = worksheet.Cells.ExportDataTable(0, 0, totalRows, totalColumns, true);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to export data to DataTable:");
                    Console.WriteLine(ex.Message);
                    return;
                }

                // Verify that all requested key columns exist
                foreach (string keyCol in keyColumns)
                {
                    if (!dataTable.Columns.Contains(keyCol))
                    {
                        Console.WriteLine($"Error: Key column \"{keyCol}\" does not exist in the exported data.");
                        return;
                    }
                }

                // Perform duplicate detection
                bool hasDuplicates = ContainsDuplicateRows(dataTable, keyColumns, out List<DataRow> duplicateRows);

                if (hasDuplicates)
                {
                    Console.WriteLine("Duplicate rows detected based on the key columns:");
                    foreach (DataRow dupRow in duplicateRows)
                    {
                        Console.WriteLine(RowToString(dupRow, keyColumns));
                    }
                }
                else
                {
                    Console.WriteLine("No duplicate rows found for the specified key columns.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Checks whether the DataTable contains duplicate rows based on the specified key columns.
        /// </summary>
        /// <param name="table">The source DataTable.</param>
        /// <param name="keyColumns">Array of column names that together form the uniqueness key.</param>
        /// <param name="duplicateRows">When true is returned, this list contains the rows that are duplicates (the second and subsequent occurrences).</param>
        /// <returns>True if duplicates exist; otherwise false.</returns>
        private static bool ContainsDuplicateRows(DataTable table, string[] keyColumns, out List<DataRow> duplicateRows)
        {
            var seenKeys = new HashSet<string>();
            duplicateRows = new List<DataRow>();

            foreach (DataRow row in table.Rows)
            {
                // Build a composite key by concatenating the string representations of the key column values
                string compositeKey = string.Join("||", keyColumns.Select(col => row[col]?.ToString() ?? string.Empty));

                if (seenKeys.Contains(compositeKey))
                {
                    duplicateRows.Add(row);
                }
                else
                {
                    seenKeys.Add(compositeKey);
                }
            }

            return duplicateRows.Count > 0;
        }

        /// <summary>
        /// Formats a DataRow for console output, showing only the key columns.
        /// </summary>
        private static string RowToString(DataRow row, string[] keyColumns)
        {
            var parts = keyColumns.Select(col => $"{col}=\"{row[col]?.ToString() ?? "NULL"}\"");
            return string.Join(", ", parts);
        }
    }
}