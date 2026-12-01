// Title: Create a named range from a filtered table column and attach a slicer using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create named range for a ListObject column without the header row | How to add a slicer to an Excel worksheet from a table column with Aspose.Cells | Programmatically enable auto‑filter on a table and link a slicer in C# using Aspose.Cells | Generate an XLSX workbook with a named range and slicer via Aspose.Cells .NET | Reference table column data as a named range for slicer source in Aspose.Cells
// Tags: Aspose.Cells ListObject column named range | Aspose.Cells worksheet slicer addition | Aspose.Cells auto‑filter table setup | Aspose.Cells export to XLSX format | Aspose.Cells C# slicer data source

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;
using Aspose.Cells.Slicers;

namespace AsposeCellsSlicerDemo
{
    // The example creates a new workbook, fills it with sample Category and Value data, converts the range into a ListObject with auto‑filter enabled, defines a named range that points to the data cells of the Category column, adds a slicer linked to that table column, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DataSheet";

                // 2. Populate sample data (Category and Value columns)
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Value");

                string[] categories = { "A", "B", "A", "C", "B", "A", "C", "B", "C", "A" };
                for (int i = 0; i < categories.Length; i++)
                {
                    worksheet.Cells[i + 1, 0].PutValue(categories[i]);          // Column A
                    worksheet.Cells[i + 1, 1].PutValue((i + 1) * 10);        // Column B
                }

                // 3. Convert the range into a table (ListObject)
                // Table range: from A1 to B{categories.Length + 1}
                int firstRow = 0;
                int firstCol = 0;
                int lastRow = categories.Length; // includes header row
                int lastCol = 1;

                int tableIndex = worksheet.ListObjects.Add(firstRow, firstCol, lastRow, lastCol, true);
                ListObject table = worksheet.ListObjects[tableIndex];
                table.DisplayName = "CategoryTable";
                table.ShowHeaderRow = true;
                table.HasAutoFilter = true; // AutoFilter is enabled by default for tables

                // 4. Create a named range that refers to the data part of the Category column
                // The data part excludes the header row.
                string columnLetter = CellsHelper.ColumnIndexToName(table.StartColumn);
                int dataStartRow = table.StartRow + 2; // +1 for zero‑based, +1 to skip header
                int dataEndRow = table.EndRow + 1;     // zero‑based to 1‑based conversion

                string refersTo = $"=DataSheet!${columnLetter}${dataStartRow}:${columnLetter}${dataEndRow}";
                int nameIndex = workbook.Worksheets.Names.Add("CategoryRange");
                Name categoryRange = workbook.Worksheets.Names[nameIndex];
                categoryRange.RefersTo = refersTo;

                // 5. Add a slicer that uses the Category column of the table as its data source
                // The slicer will be placed starting at cell D2 (row index 1, column index 3)
                worksheet.Slicers.Add(table, table.ListColumns[0], 1, 3);

                // 6. Save the workbook
                string outputPath = "NamedRangeSlicerDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Named range 'CategoryRange' refers to: {refersTo}");
                Console.WriteLine("Slicer added for the 'Category' column of the table.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
