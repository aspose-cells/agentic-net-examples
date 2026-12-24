using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace DynamicNamedRangeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DataSheet";
                Cells cells = worksheet.Cells;

                // Populate initial data (header + 3 rows)
                string[] headers = { "ID", "Product", "Quantity" };
                for (int col = 0; col < headers.Length; col++)
                {
                    cells[0, col].PutValue(headers[col]);
                }

                object[,] data = {
                    { 1, "Apple", 10 },
                    { 2, "Banana", 20 },
                    { 3, "Cherry", 30 }
                };

                for (int row = 0; row < data.GetLength(0); row++)
                {
                    for (int col = 0; col < data.GetLength(1); col++)
                    {
                        cells[row + 1, col].PutValue(data[row, col]);
                    }
                }

                // Create a ListObject (Excel Table) covering the data range
                // Parameters: firstRow, firstColumn, totalRows, totalColumns, hasHeaders
                int tableIndex = worksheet.ListObjects.Add(0, 0, data.GetLength(0) + 1, headers.Length, true);
                ListObject table = worksheet.ListObjects[tableIndex];
                table.DisplayName = "SalesTable";          // Table name used in formulas
                table.ShowTotals = true;                  // Show totals row
                table.ListColumns[2].TotalsCalculation = TotalsCalculation.Sum; // Sum Quantity

                // Create a dynamic named range that refers to the entire table (including header and totals)
                // The formula uses the structured reference syntax: =SalesTable[#All]
                const string dynamicRangeName = "DynamicSalesRange";
                int nameIdx = workbook.Worksheets.Names.Add(dynamicRangeName);
                Name dynamicRange = workbook.Worksheets.Names[nameIdx];
                dynamicRange.RefersTo = "=SalesTable[#All]";

                // Save the initial workbook
                string initialFile = "DynamicRange_Initial.xlsx";
                workbook.Save(initialFile, SaveFormat.Xlsx);
                Console.WriteLine($"Initial workbook saved as '{initialFile}'.");
                Console.WriteLine($"Named range '{dynamicRangeName}' refers to: {dynamicRange.RefersTo}");

                // ------------------------------
                // Add new rows to the table
                // ------------------------------

                // Determine new total rows (existing rows + 2 new rows)
                int newDataRows = 2;
                int currentDataRows = table.EndRow - table.StartRow + 1; // includes header row
                int newTotalRows = currentDataRows + newDataRows;

                // Resize the table to include the new rows
                // Parameters: startRow, startColumn, totalRows, totalColumns, updateReferences
                table.Resize(table.StartRow, table.StartColumn, newTotalRows, table.EndColumn - table.StartColumn + 1, true);

                // Populate the newly added rows
                object[,] newData = {
                    { 4, "Date", 40 },
                    { 5, "Elderberry", 50 }
                };

                for (int row = 0; row < newData.GetLength(0); row++)
                {
                    for (int col = 0; col < newData.GetLength(1); col++)
                    {
                        // Row index in worksheet = table.StartRow + 1 (header) + existing rows + current iteration
                        int worksheetRow = table.StartRow + 1 + data.GetLength(0) + row;
                        cells[worksheetRow, col].PutValue(newData[row, col]);
                    }
                }

                // Recalculate formulas (totals row)
                workbook.CalculateFormula();

                // Save the workbook after adding rows
                string expandedFile = "DynamicRange_Expanded.xlsx";
                workbook.Save(expandedFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook after adding rows saved as '{expandedFile}'.");
                Console.WriteLine($"Named range '{dynamicRangeName}' still refers to: {dynamicRange.RefersTo}");

                // Verify that the named range now covers the expanded area
                // Retrieve the range object via the name (fully qualified to avoid ambiguity)
                Aspose.Cells.Range namedRange = workbook.Worksheets.GetRangeByName(dynamicRangeName);
                Console.WriteLine($"Named range actual address after expansion: {namedRange.RefersTo}");

                // Output a simple verification of row and column count inside the named range
                int rowsInRange = namedRange.RowCount;
                int colsInRange = namedRange.ColumnCount;
                Console.WriteLine($"Named range now contains {rowsInRange} rows and {colsInRange} columns.");

                Console.WriteLine("Demo completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}