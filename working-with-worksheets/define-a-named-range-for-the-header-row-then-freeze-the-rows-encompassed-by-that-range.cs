using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // Populate the header row with sample titles
            sheet.Cells["A1"].PutValue("ID");
            sheet.Cells["B1"].PutValue("Name");
            sheet.Cells["C1"].PutValue("Quantity");
            sheet.Cells["D1"].PutValue("Price");

            // --------------------------------------------------------------------
            // 1. Define a named range that covers the header row (A1:D1)
            // --------------------------------------------------------------------
            // The address must include the sheet name, e.g. Data!$A$1:$D$1
            string headerRangeAddress = $"{sheet.Name}!$A$1:$D$1";

            // Add the named range to the workbook's Names collection (via Worksheets)
            // Older Aspose.Cells versions use Add(string name) and then set RefersTo.
            int nameIndex = workbook.Worksheets.Names.Add("HeaderRow");
            Name headerName = workbook.Worksheets.Names[nameIndex];
            headerName.RefersTo = headerRangeAddress;

            // --------------------------------------------------------------------
            // 2. Determine how many rows the named range spans
            // --------------------------------------------------------------------
            // The RefersTo property returns a string like "Data!$A$1:$D$1"
            string refersTo = headerName.RefersTo;

            // Split into sheet part and range part (e.g. "Data" and "$A$1:$D$1")
            string[] parts = refersTo.Split('!');
            if (parts.Length != 2)
            {
                Console.WriteLine("Unexpected named range format. Freezing first row as fallback.");
                FreezeRows(sheet, 1);
                SaveWorkbook(workbook);
                return;
            }

            string rangePart = parts[1]; // "$A$1:$D$1"
            string[] cellAddresses = rangePart.Split(':');
            if (cellAddresses.Length != 2)
            {
                Console.WriteLine("Unexpected range part format. Freezing first row as fallback.");
                FreezeRows(sheet, 1);
                SaveWorkbook(workbook);
                return;
            }

            // Convert cell addresses (e.g. "$A$1") to zero‑based row indexes
            int startRow = CellReferenceHelper.CellNameToRow(cellAddresses[0]);
            int endRow   = CellReferenceHelper.CellNameToRow(cellAddresses[1]);

            int rowsToFreeze = endRow - startRow + 1;
            if (rowsToFreeze <= 0)
            {
                Console.WriteLine("Named range does not contain any rows. No freeze applied.");
            }
            else
            {
                // ----------------------------------------------------------------
                // 3. Freeze the rows encompassed by the named range
                // ----------------------------------------------------------------
                FreezeRows(sheet, rowsToFreeze);
            }

            // Save the workbook to disk
            SaveWorkbook(workbook);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }

    /// <summary>
    /// Applies FreezePanes to freeze the specified number of top rows.
    /// </summary>
    static void FreezeRows(Worksheet sheet, int rowsToFreeze)
    {
        // column = 0 (no frozen columns), freezedColumns = 0
        // row = rowsToFreeze (the first row that remains scrollable)
        sheet.FreezePanes(rowsToFreeze, 0, rowsToFreeze, 0);
        Console.WriteLine($"Frozen the first {rowsToFreeze} row(s).");
    }

    /// <summary>
    /// Saves the workbook to a file and reports the location.
    /// </summary>
    static void SaveWorkbook(Workbook workbook)
    {
        const string outFile = "HeaderFreezeDemo.xlsx";

        try
        {
            // Ensure the directory exists (if a path is provided)
            string directory = Path.GetDirectoryName(outFile);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }

            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outFile}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}

/// <summary>
/// Helper utilities for converting Excel cell references.
/// </summary>
static class CellReferenceHelper
{
    /// <summary>
    /// Converts a cell address (e.g. "$A$5") to a zero‑based row index.
    /// </summary>
    public static int CellNameToRow(string cellName)
    {
        // Strip any '$' characters
        string cleaned = cellName.Replace("$", "");

        // Find the first digit – everything after that is the row number
        int i = 0;
        while (i < cleaned.Length && !char.IsDigit(cleaned[i]))
            i++;

        if (i == cleaned.Length)
            throw new ArgumentException($"Invalid cell address: {cellName}");

        string rowPart = cleaned.Substring(i);
        // Excel rows are 1‑based; convert to zero‑based
        return int.Parse(rowPart) - 1;
    }
}