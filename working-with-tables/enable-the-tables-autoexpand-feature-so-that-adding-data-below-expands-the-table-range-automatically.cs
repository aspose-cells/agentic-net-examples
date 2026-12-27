using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables; // Required for ListObject and TableStyleType

namespace AsposeCellsTableAutoExpandDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output Excel file
            const string outputPath = "TableAutoExpandDemo.xlsx";

            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // Populate initial data for the table (3 rows, 3 columns)
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["C1"].PutValue("Score");

                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alice");
                sheet.Cells["C2"].PutValue(85);

                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Bob");
                sheet.Cells["C3"].PutValue(92);

                // Define the range that will become a table (ListObject)
                // The range includes the header row
                int firstRow = 0;   // zero‑based index for row 1
                int firstCol = 0;   // zero‑based index for column A
                int totalRows = 3;  // header + 2 data rows
                int totalCols = 3;  // columns A‑C

                // Add a ListObject (table) to the worksheet.
                // The last parameter indicates that the range has a header row.
                int tableIndex = sheet.ListObjects.Add(
                    firstRow,
                    firstCol,
                    firstRow + totalRows - 1,
                    firstCol + totalCols - 1,
                    true);

                ListObject table = sheet.ListObjects[tableIndex];

                // OPTIONAL: Apply a built‑in table style for visual clarity
                table.TableStyleType = TableStyleType.TableStyleMedium2;

                // Add new data *below* the current table range.
                sheet.Cells["A4"].PutValue(3);
                sheet.Cells["B4"].PutValue("Charlie");
                sheet.Cells["C4"].PutValue(78);

                sheet.Cells["A5"].PutValue(4);
                sheet.Cells["B5"].PutValue("Diana");
                sheet.Cells["C5"].PutValue(91);

                // Resize the table to include the new rows.
                // The Resize method requires the hasHeaders flag.
                try
                {
                    table.Resize(firstRow, firstCol, totalRows + 2, totalCols, true);
                }
                catch (Exception resizeEx)
                {
                    Console.WriteLine($"Resize failed: {resizeEx.Message}");
                }

                // Verify the expanded range using ListObject properties
                try
                {
                    Console.WriteLine($"Table now covers rows {table.StartRow} to {table.EndRow}, columns {table.StartColumn} to {table.EndColumn}.");
                }
                catch (Exception rangeEx)
                {
                    Console.WriteLine($"Unable to retrieve table range: {rangeEx.Message}");
                }

                // Ensure the output directory exists (if a directory part is present)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Failed to save workbook: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}