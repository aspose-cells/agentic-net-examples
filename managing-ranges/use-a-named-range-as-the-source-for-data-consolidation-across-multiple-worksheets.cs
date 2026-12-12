// Title: Consolidate data from multiple worksheets using worksheet‑scoped named ranges in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy data from a named range across sheets into a summary worksheet | C# consolidate monthly sheet data into one sheet using named ranges with Aspose.Cells | Retrieve worksheet‑scoped named ranges and merge them without headers in Aspose.Cells | How to add a source sheet name column when merging named ranges in Aspose.Cells C# | Aspose.Cells .NET create a consolidated report from several worksheets using named ranges
// Tags: named range consolidation Aspose.Cells C# | worksheet scoped named range Aspose.Cells | copy range without header Aspose.Cells | merge multiple worksheets into one Aspose.Cells | add source sheet identifier Aspose.Cells

using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace NamedRangeConsolidationDemo
{
    // The example creates a workbook with three monthly worksheets, defines a worksheet‑scoped named range on each sheet, and then builds a 'Consolidated' worksheet. It retrieves each named range by its generated name, copies only the data rows (skipping the header) to the destination sheet, and inserts the originating sheet name in the first column of each copied row. The result is saved as ConsolidatedResult.xlsx, and the code also demonstrates how to list all named ranges in the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // -----------------------------------------------------------------
                // 1. Prepare source worksheets with sample data and a named range
                // -----------------------------------------------------------------
                string[] sheetNames = { "January", "February", "March" };
                for (int i = 0; i < sheetNames.Length; i++)
                {
                    Worksheet ws;
                    if (i == 0)
                    {
                        // The first worksheet already exists
                        ws = workbook.Worksheets[0];
                        ws.Name = sheetNames[i];
                    }
                    else
                    {
                        ws = workbook.Worksheets.Add(sheetNames[i]);
                    }

                    // Populate some sample data (A1:B3)
                    ws.Cells["A1"].PutValue("Item");
                    ws.Cells["B1"].PutValue("Quantity");
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue(10 + i * 5);
                    ws.Cells["A3"].PutValue("Banana");
                    ws.Cells["B3"].PutValue(20 + i * 3);

                    // Define a named range that covers the data (including header)
                    // The name is scoped to the worksheet (unique per sheet)
                    string rangeName = $"{sheetNames[i]}Data";
                    AsposeRange dataRange = ws.Cells.CreateRange("A1:B3");
                    dataRange.Name = rangeName;
                }

                // ---------------------------------------------------------------
                // 2. Create a destination worksheet that will hold the consolidation
                // ---------------------------------------------------------------
                Worksheet destSheet = workbook.Worksheets.Add("Consolidated");
                // Write header for the consolidated view
                destSheet.Cells["A1"].PutValue("SourceSheet");
                destSheet.Cells["B1"].PutValue("Item");
                destSheet.Cells["C1"].PutValue("Quantity");

                int destCurrentRow = 1; // zero‑based index; row 1 is the second row (after header)

                // ---------------------------------------------------------------
                // 3. Loop through each source worksheet, retrieve its named range,
                //    and copy the data into the destination sheet.
                // ---------------------------------------------------------------
                foreach (string sheetName in sheetNames)
                {
                    string rangeName = $"{sheetName}Data";

                    // Retrieve the named range (returns null if not found)
                    AsposeRange srcRange = workbook.Worksheets.GetRangeByName(rangeName);
                    if (srcRange == null)
                    {
                        Console.WriteLine($"Named range \"{rangeName}\" not found in workbook. Skipping sheet \"{sheetName}\".");
                        continue;
                    }

                    // The source range includes the header row. We will copy only the data rows
                    // (i.e., rows 1..RowCount-1) to avoid repeating headers.
                    int dataRows = srcRange.RowCount - 1; // exclude header
                    int dataCols = srcRange.ColumnCount;

                    // Create a destination range sized to hold the data rows (plus one column for sheet name)
                    AsposeRange destRange = destSheet.Cells.CreateRange(destCurrentRow, 1, dataRows, dataCols);

                    // Build a source range that starts after the header row
                    AsposeRange srcDataRange = srcRange.Worksheet.Cells.CreateRange(
                        srcRange.FirstRow + 1,
                        srcRange.FirstColumn,
                        dataRows,
                        dataCols);

                    // Copy the data part (skip header) from source to destination
                    srcDataRange.Copy(destRange);

                    // Fill the first column of each copied row with the source sheet name
                    for (int r = 0; r < dataRows; r++)
                    {
                        destSheet.Cells[destCurrentRow + r, 0].PutValue(sheetName);
                    }

                    // Advance the destination row pointer
                    destCurrentRow += dataRows;
                }

                // ---------------------------------------------------------------
                // 4. Save the workbook
                // ---------------------------------------------------------------
                string outputPath = "ConsolidatedResult.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving workbook: {ex.Message}");
                }

                // ---------------------------------------------------------------
                // 5. Optional: List all named ranges present in the workbook
                // ---------------------------------------------------------------
                try
                {
                    AsposeRange[] allNamedRanges = workbook.Worksheets.GetNamedRanges();
                    if (allNamedRanges != null && allNamedRanges.Length > 0)
                    {
                        Console.WriteLine("\nNamed ranges defined in the workbook:");
                        foreach (AsposeRange nr in allNamedRanges)
                        {
                            Console.WriteLine($"- {nr.Name}: {nr.Address}");
                        }
                    }
                    else
                    {
                        Console.WriteLine("\nNo named ranges found in the workbook.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error retrieving named ranges: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
