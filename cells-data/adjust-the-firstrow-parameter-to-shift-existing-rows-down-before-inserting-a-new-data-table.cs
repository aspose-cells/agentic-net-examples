// Title: Shift existing rows down and insert a DataTable at a specific position using Aspose.Cells for .NET
// Common Searches: how to insert a DataTable into an Excel worksheet and push existing rows down with Aspose.Cells C# | Aspose.Cells C# example for inserting empty rows before importing a new table | using Cells.InsertRows to offset data import location in a .NET workbook | import DataTable with column headers at a given row using Aspose.Cells | C# code to shift rows and add a product table in an XLSX file with Aspose.Cells
// Tags: Cells.InsertRows operation Aspose.Cells | ImportData with ImportTableOptions for DataTable | insert DataTable at specific row Aspose.Cells | shift rows before data import .NET | save workbook as XLSX using Aspose.Cells

using System;
using System.Data;
using Aspose.Cells;

namespace AsposeCellsInsertShiftDemo
{
    // The example creates a workbook, adds initial data, builds a DataTable of products, inserts empty rows at a chosen index with Cells.InsertRows to move existing rows down, then imports the DataTable (including column headers) at that position using ImportData and ImportTableOptions, and finally saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate initial data (rows 0‑4)
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Name");
                cells["A2"].PutValue(1);
                cells["B2"].PutValue("Alice");
                cells["A3"].PutValue(2);
                cells["B3"].PutValue("Bob");
                cells["A4"].PutValue(3);
                cells["B4"].PutValue("Charlie");
                cells["A5"].PutValue(4);
                cells["B5"].PutValue("Diana");

                Console.WriteLine("Initial worksheet data created.");

                // Build a DataTable with the new data to insert
                DataTable newTable = new DataTable("NewData");
                newTable.Columns.Add("Product", typeof(string));
                newTable.Columns.Add("Quantity", typeof(int));
                newTable.Columns.Add("Price", typeof(double));

                newTable.Rows.Add("Apple", 10, 0.5);
                newTable.Rows.Add("Banana", 20, 0.3);
                newTable.Rows.Add("Cherry", 15, 1.2);

                // Row index (0‑based) where the new table should start
                int insertionRow = 2; // third row in Excel

                // Insert empty rows to shift existing rows down
                int rowsToInsert = newTable.Rows.Count;
                cells.InsertRows(insertionRow, rowsToInsert);
                Console.WriteLine($"Inserted {rowsToInsert} empty rows at index {insertionRow}.");

                // Import the DataTable into the worksheet at the desired location
                // Use Cells.ImportData with ImportTableOptions
                ImportTableOptions importOptions = new ImportTableOptions
                {
                    IsFieldNameShown = true // import column headers
                };
                cells.ImportData(newTable, insertionRow, 0, importOptions);
                Console.WriteLine("New data table imported successfully.");

                // Save the workbook
                string outputPath = "ShiftedRowsDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
