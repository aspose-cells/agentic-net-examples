// Title: Create a dynamic named range that automatically expands with an Excel table in C# using Aspose.Cells
// Common Searches: Aspose.Cells C# expand named range when adding rows to a ListObject | Resize an Excel table programmatically and keep the structured reference updated with Aspose.Cells | Create a dynamic named range for a table using MyTable[#All] in .NET | Add new rows to an Aspose.Cells worksheet and have the named range grow automatically | C# example of using ListObject.Resize to update a named range in an XLSX file
// Tags: Aspose.Cells dynamic named range | C# ListObject resize Aspose.Cells | Excel table structured reference Aspose.Cells | auto‑expanding named range .NET | Aspose.Cells create ListObject with headers

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace DynamicNamedRangeDemo
{
    // Alias to avoid conflict with System.Range (C# 8+)
    using AsposeRange = Aspose.Cells.Range;

    // The example creates a workbook, defines a ListObject (Excel table) with headers, adds a named range that references the table via a structured reference, appends additional rows, resizes the table using ListObject.Resize, and shows that the named range automatically reflects the expanded range before saving the file as an XLSX workbook.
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

                // 2. Populate header row
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Name");
                cells["C1"].PutValue("Quantity");

                // 3. Add some initial data rows (rows 2‑5)
                for (int row = 2; row <= 5; row++)
                {
                    cells[row - 1, 0].PutValue(row - 1);                     // ID
                    cells[row - 1, 1].PutValue($"Item {row - 1}");          // Name
                    cells[row - 1, 2].PutValue((row - 1) * 10);            // Quantity
                }

                // 4. Create a ListObject (Excel Table) covering A1:C5
                ListObjectCollection tables = worksheet.ListObjects;
                int tableIndex = tables.Add(0, 0, 4, 2, true); // startRow, startColumn, endRow, endColumn, hasHeaders
                ListObject table = tables[tableIndex];
                table.DisplayName = "MyTable";
                table.ShowTotals = true;
                table.ListColumns[2].TotalsCalculation = TotalsCalculation.Sum; // Sum of Quantity column

                // 5. Add a named range that refers to the whole table using a structured reference
                int nameIndex = workbook.Worksheets.Names.Add("MyDynamicRange");
                Name dynamicName = workbook.Worksheets.Names[nameIndex];
                dynamicName.RefersTo = "=MyTable[#All]";

                // 6. Verify the named range currently points to the correct address
                AsposeRange currentRange = workbook.Worksheets.GetRangeByName("MyDynamicRange");
                Console.WriteLine($"Initial dynamic range address: {currentRange.RefersTo}");

                // 7. Add new rows *outside* the current table range (rows 6‑7)
                int newRowsStart = 6; // Excel row 6 (zero‑based index 5)
                for (int row = newRowsStart; row < newRowsStart + 2; row++)
                {
                    cells[row - 1, 0].PutValue(row - 1);                     // ID
                    cells[row - 1, 1].PutValue($"Item {row - 1}");          // Name
                    cells[row - 1, 2].PutValue((row - 1) * 10);            // Quantity
                }

                // 8. Resize the table to include the newly added rows.
                //    Resize parameters: startRow, startColumn, endRow, endColumn, keepDataSource (true)
                table.Resize(table.StartRow, table.StartColumn, newRowsStart + 1, table.EndColumn, true);

                // 9. After resizing, the named range should automatically reflect the new size.
                AsposeRange updatedRange = workbook.Worksheets.GetRangeByName("MyDynamicRange");
                Console.WriteLine($"Updated dynamic range address: {updatedRange.RefersTo}");
                int startRow = updatedRange.FirstRow + 1; // Convert zero‑based to Excel row number
                int endRow = updatedRange.FirstRow + updatedRange.RowCount; // Inclusive end row
                Console.WriteLine($"Range spans rows {startRow} to {endRow}");

                // 10. Save the workbook
                string outputPath = "DynamicNamedRangeDemo.xlsx";
                try
                {
                    // Ensure the directory exists
                    string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                    if (!Directory.Exists(directory))
                    {
                        Directory.CreateDirectory(directory);
                    }

                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outputPath}'. Open it in Excel to see the table and the dynamic named range.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Failed to save workbook: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
