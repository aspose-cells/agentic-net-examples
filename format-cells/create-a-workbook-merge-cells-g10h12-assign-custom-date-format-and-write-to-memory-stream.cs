// Title: Merge cells G10:H12, apply a custom date format, and save the workbook to a MemoryStream with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# merge a range of cells and format as date | Save an Aspose.Cells workbook to a MemoryStream in XLSX format | Apply a custom date style to merged cells using Aspose.Cells .NET | Write the current DateTime into merged cells G10:H12 with Aspose.Cells | Generate an in‑memory Excel workbook without creating a file using Aspose.Cells
// Tags: merge cells range Aspose.Cells | custom date format style Aspose.Cells | save workbook to memory stream XLSX | apply style to merged cell C# | in‑memory workbook generation Aspose.Cells | set cell value DateTime Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsMergeAndFormat
{
    // The example creates a new workbook, merges the range G10:H12, inserts the current date into the merged cell, applies a custom "dd-mmm-yyyy" date style, and saves the workbook to a MemoryStream in XLSX format using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Merge cells G10:H12
            // Row and column indexes are zero‑based (G = 6, H = 7, row 10 = index 9)
            int startRow = 9;      // Row 10
            int startColumn = 6;   // Column G
            int totalRows = 3;     // Rows 10,11,12
            int totalColumns = 2;  // Columns G,H
            worksheet.Cells.Merge(startRow, startColumn, totalRows, totalColumns);

            // Put a sample date value into the merged cell (top‑left cell of the range)
            worksheet.Cells[startRow, startColumn].PutValue(DateTime.Now);

            // Create a custom style with a date format
            Style customDateStyle = workbook.CreateStyle();
            // Use a custom format string, e.g., "dd-mmm-yyyy"
            customDateStyle.Custom = "dd-mmm-yyyy";

            // Apply the style to the merged cell
            worksheet.Cells[startRow, startColumn].SetStyle(customDateStyle);

            // Save the workbook to a memory stream in XLSX format
            using (MemoryStream ms = new MemoryStream())
            {
                workbook.Save(ms, SaveFormat.Xlsx);

                // Optionally, you can use the stream here (e.g., send over network, write to file, etc.)
                // For demonstration, write the stream length to console
                Console.WriteLine($"Workbook saved to memory stream. Length = {ms.Length} bytes.");

                // If you need to persist the stream to a file for verification, uncomment the following:
                // File.WriteAllBytes("MergedDateWorkbook.xlsx", ms.ToArray());
            }

            // Clean up
            workbook.Dispose();

            Console.WriteLine("Operation completed successfully.");
        }
    }
}
