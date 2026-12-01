// Title: Convert an Aspose.Cells ListObject (table) to a range and copy it to another worksheet using C#
// Common Searches: C# Aspose.Cells copy table range to a different worksheet | Convert ListObject to Range and duplicate it on another sheet with Aspose.Cells | Aspose.Cells Range.Copy example for copying a table to a new worksheet in C# | How to copy an Excel table created by Aspose.Cells to another sheet as a range | Aspose.Cells create destination range with same dimensions as source table C#
// Tags: Aspose.Cells ListObject to Range conversion C# | Range.Copy between worksheets Aspose.Cells | copy table data to another sheet Aspose.Cells | matching destination range creation Aspose.Cells | apply TableStyleType before copying Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Tables; // For ListObject and TableStyleType
using AsposeRange = Aspose.Cells.Range; // Resolve ambiguity with System.Range

namespace AsposeCellsTableToRangeCopy
{
    // The example creates a workbook, builds sample data, converts the data area into a ListObject (table), retrieves its Range, adds a destination worksheet, creates a same‑size Range on the new sheet, copies the source range using Range.Copy, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sourceSheet = workbook.Worksheets[0];
                sourceSheet.Name = "Source";

                // -----------------------------------------------------------------
                // 2. Populate some sample data that will become a table.
                // -----------------------------------------------------------------
                // Header row
                sourceSheet.Cells["A1"].PutValue("Product");
                sourceSheet.Cells["B1"].PutValue("Quantity");
                sourceSheet.Cells["C1"].PutValue("Price");

                // Data rows
                string[,] data = {
                    { "Apple",  "10", "0.5" },
                    { "Banana", "20", "0.3" },
                    { "Cherry", "15", "0.8" },
                    { "Date",   "5",  "1.2" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    for (int j = 0; j < data.GetLength(1); j++)
                    {
                        sourceSheet.Cells[i + 1, j].PutValue(data[i, j]);
                    }
                }

                // -----------------------------------------------------------------
                // 3. Convert the populated area into a table (ListObject).
                // -----------------------------------------------------------------
                int firstRow = 0;
                int firstColumn = 0;
                int totalRows = data.GetLength(0) + 1; // +1 for header
                int totalColumns = data.GetLength(1);
                int tableIndex = sourceSheet.ListObjects.Add(firstRow, firstColumn, totalRows, totalColumns, true);
                ListObject table = sourceSheet.ListObjects[tableIndex];

                // Set a display name for the table (Aspose.Cells uses DisplayName)
                table.DisplayName = "ProductsTable";

                // Apply a built‑in style to the table for visual clarity
                table.TableStyleType = TableStyleType.TableStyleMedium9;

                // -----------------------------------------------------------------
                // 4. Retrieve the Range that represents the whole table (including header).
                // -----------------------------------------------------------------
                AsposeRange tableRange = sourceSheet.Cells.CreateRange(firstRow, firstColumn, totalRows, totalColumns);

                // -----------------------------------------------------------------
                // 5. Add a destination worksheet where the range will be copied.
                // -----------------------------------------------------------------
                Worksheet destSheet = workbook.Worksheets[workbook.Worksheets.Add()];
                destSheet.Name = "Destination";

                // Determine where to paste – start at cell A1 of the destination sheet
                int destStartRow = 0;
                int destStartColumn = 0;

                // Create a destination range with the same size as the source table range
                AsposeRange destRange = destSheet.Cells.CreateRange(
                    destStartRow,
                    destStartColumn,
                    tableRange.RowCount,
                    tableRange.ColumnCount);

                // -----------------------------------------------------------------
                // 6. Copy the table range to the destination range using Range.Copy.
                // -----------------------------------------------------------------
                tableRange.Copy(destRange);

                // -----------------------------------------------------------------
                // 7. Save the workbook to verify the result.
                // -----------------------------------------------------------------
                string outputPath = "TableToRangeCopyDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The table has been converted to a range and copied to the 'Destination' worksheet.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
