// Title: How to insert a new row into an Aspose.Cells ListObject table and populate it from a Dictionary in C#
// Common Searches: c# add a new row to an Aspose.Cells ListObject table using a Dictionary | populate Aspose.Cells table row with values from a Dictionary<string, object> | resize Aspose.Cells ListObject after inserting a row programmatically | match dictionary keys to ListObject column names in Aspose.Cells C# | insert row after table range and update table size Aspose.Cells C# | use PutCellValue to fill a ListObject row from a dictionary in C#
// Tags: insert row into Aspose.Cells ListObject | populate ListObject row from dictionary C# | resize Aspose.Cells table after row insertion | map dictionary keys to ListObject columns | use PutCellValue with ListObject in C#

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsTableInsert
{
    // The example creates a workbook, defines a ListObject table with headers, inserts a new row after the existing range, resizes the table to include the new row, and fills the row by matching dictionary keys to column names using PutCellValue, then saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // 2. Populate header row (A1, B1, C1) and a couple of data rows
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Name");
                cells["C1"].PutValue("Score");

                cells["A2"].PutValue(1);
                cells["B2"].PutValue("Alice");
                cells["C2"].PutValue(85);

                cells["A3"].PutValue(2);
                cells["B3"].PutValue("Bob");
                cells["C3"].PutValue(92);

                // 3. Create a ListObject (table) that includes the data above (A1:C3)
                int tableIndex = worksheet.ListObjects.Add(0, 0, 2, 2, true);
                ListObject table = worksheet.ListObjects[tableIndex];
                table.DisplayName = "Students";
                table.ShowTotals = true; // optional, just to demonstrate table features

                // 4. Prepare a dictionary with column names as keys and values to insert
                var newRowData = new Dictionary<string, object>
                {
                    { "ID", 3 },
                    { "Name", "Charlie" },
                    { "Score", 78 }
                };

                // 5. Insert a new row after the current table range and resize the table
                int insertRowIndex = table.EndRow + 1; // row after the table
                worksheet.Cells.InsertRows(insertRowIndex, 1);
                // Resize the table to include the newly inserted row
                table.Resize(table.StartRow, table.StartColumn, table.EndRow + 1, table.EndColumn, true);

                // The offset of the newly added row within the table (zero‑based, includes header)
                int newRowOffset = table.EndRow - table.StartRow;

                // 6. Populate the new row using the dictionary
                foreach (var kvp in newRowData)
                {
                    // Find the column index that matches the dictionary key (column name)
                    int columnIndex = -1;
                    for (int i = 0; i < table.ListColumns.Count; i++)
                    {
                        if (string.Equals(table.ListColumns[i].Name, kvp.Key, StringComparison.OrdinalIgnoreCase))
                        {
                            columnIndex = i;
                            break;
                        }
                    }

                    if (columnIndex >= 0)
                    {
                        // PutCellValue(rowOffset, columnOffset, value)
                        table.PutCellValue(newRowOffset, columnIndex, kvp.Value);
                    }
                    else
                    {
                        Console.WriteLine($"Warning: Column '{kvp.Key}' not found in the table. Skipping this value.");
                    }
                }

                // 7. Save the workbook to verify the result
                string outputPath = "TableWithInsertedRow.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
