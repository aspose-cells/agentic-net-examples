// Title: C# example: Convert an Aspose.Cells ListObject (Excel table) to a regular range while retaining cell formulas
// Common Searches: Aspose.Cells C# convert Excel table to range without losing formulas | How to keep formulas when removing a ListObject using Aspose.Cells | C# ListObject.ConvertToRange example preserving formulas | Remove table but retain formulas in Aspose.Cells workbook C# | Convert Excel ListObject to normal range with formula preservation in .NET
// Tags: Aspose.Cells ListObject.ConvertToRange method | retain cell formulas after table conversion | C# convert ListObject to plain range | Aspose.Cells remove table while keeping formulas | Excel workbook range conversion with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace ListObjectToRangeDemo
{
    // Demonstrates loading or creating an Excel workbook with a ListObject that contains formulas, locating the first table, invoking ListObject.ConvertToRange() to replace the table with a regular cell range, verifying that the original formulas remain intact, and saving the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Ensure we have a workbook with a ListObject (table) that contains formulas
            Workbook workbook;
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from '{inputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load '{inputPath}': {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a sample workbook with a table and formulas
                workbook = CreateSampleWorkbookWithTable();
                try
                {
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook created and saved as '{inputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save sample workbook: {ex.Message}");
                    return;
                }
            }

            // Access the first worksheet (assumed to contain the table)
            Worksheet sheet = workbook.Worksheets[0];

            // Find the first ListObject (table) in the worksheet
            if (sheet.ListObjects.Count == 0)
            {
                Console.WriteLine("No ListObject (table) found in the worksheet.");
                return;
            }

            ListObject table = sheet.ListObjects[0];
            Console.WriteLine($"Found table: DisplayName='{table.DisplayName}', Range={table.StartRow},{table.StartColumn} to {table.EndRow},{table.EndColumn}");

            // Preserve formulas: ConvertToRange will keep existing formulas intact.
            // Optionally, you can specify TableToRangeOptions if you need custom behavior.
            try
            {
                // Simple conversion without options
                table.ConvertToRange();

                // After conversion, the ListObject is removed from the worksheet.
                // The cells that were part of the table are now a normal range.
                Console.WriteLine("Table successfully converted to a regular range.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during ConvertToRange: {ex.Message}");
                return;
            }

            // Verify that formulas are still present in the former table area
            Console.WriteLine("Verifying formulas in the converted range:");
            for (int row = table.StartRow; row <= table.EndRow; row++)
            {
                for (int col = table.StartColumn; col <= table.EndColumn; col++)
                {
                    Cell cell = sheet.Cells[row, col];
                    if (!string.IsNullOrEmpty(cell.Formula))
                    {
                        Console.WriteLine($"Cell {cell.Name} contains formula: {cell.Formula}");
                    }
                }
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Modified workbook saved as '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save output workbook: {ex.Message}");
            }
        }

        /// <returns>A Workbook instance ready for processing.</returns>
        private static Workbook CreateSampleWorkbookWithTable()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Populate header
            cells[0, 0].PutValue("Item");
            cells[0, 1].PutValue("Quantity");
            cells[0, 2].PutValue("UnitPrice");
            cells[0, 3].PutValue("Total"); // This column will contain a formula

            // Populate some rows
            string[] items = { "Apple", "Banana", "Orange", "Grape" };
            double[] quantities = { 10, 5, 8, 12 };
            double[] unitPrices = { 0.5, 0.3, 0.4, 0.6 };

            for (int i = 0; i < items.Length; i++)
            {
                int row = i + 1;
                cells[row, 0].PutValue(items[i]);
                cells[row, 1].PutValue(quantities[i]);
                cells[row, 2].PutValue(unitPrices[i]);

                // Formula: Quantity * UnitPrice
                cells[row, 3].Formula = $"=B{row + 1}*C{row + 1}";
            }

            // Add a ListObject (table) covering the data range including the formula column
            int firstRow = 0;
            int firstCol = 0;
            int lastRow = items.Length;
            int lastCol = 3;
            int tableIndex = ws.ListObjects.Add(firstRow, firstCol, lastRow, lastCol, true);
            ListObject table = ws.ListObjects[tableIndex];
            table.DisplayName = "SalesTable";
            table.ShowTotals = true;
            // Set totals calculation for the Total column
            table.ListColumns[3].TotalsCalculation = TotalsCalculation.Sum;

            // Optionally, apply a built‑in style
            table.TableStyleType = TableStyleType.TableStyleMedium9;

            return wb;
        }
    }
}
