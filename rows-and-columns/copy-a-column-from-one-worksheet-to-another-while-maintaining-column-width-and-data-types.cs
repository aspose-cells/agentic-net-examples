// Title: Copy a column between worksheets while keeping its width and data types using Aspose.Cells for .NET
// Common Searches: Aspose.Cells copy column from source sheet to destination sheet preserving column width C# | C# copy Excel column with formatting and data types using Aspose.Cells | How to retain column width when moving a column between worksheets in Aspose.Cells | Copy column and keep row heights Aspose.Cells .NET example | Using Cells.CopyColumn to duplicate a column with formulas in C#
// Tags: Cells.CopyColumn usage Aspose.Cells | maintain column width during copy Aspose.Cells | duplicate worksheet column with data types C# | copy column formatting Aspose.Cells .NET | set column width programmatically Aspose.Cells

using System;
using Aspose.Cells;

namespace CopyColumnExample
{
    // The example loads an Excel workbook, selects a source worksheet (named "Source" or the first sheet) and a destination worksheet (named "Destination" or creates one), copies column A to column B with Cells.CopyColumn to preserve data, formulas, and formatting, copies the source column's width to the destination column, optionally copies row heights for used rows, and saves the result as a new XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            // Ensure the input file exists at the specified location.
            string inputFilePath = "input.xlsx";
            string outputFilePath = "output.xlsx";

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputFilePath);

                // Get the source worksheet. Change the name or index as needed.
                Worksheet sourceSheet = workbook.Worksheets["Source"];
                if (sourceSheet == null)
                {
                    // Fallback to the first worksheet if the named sheet does not exist.
                    sourceSheet = workbook.Worksheets[0];
                    Console.WriteLine("Source worksheet named 'Source' not found. Using the first worksheet.");
                }

                // Get (or create) the destination worksheet.
                Worksheet destinationSheet = workbook.Worksheets["Destination"];
                if (destinationSheet == null)
                {
                    // Add a new worksheet at the end of the workbook.
                    int newIndex = workbook.Worksheets.Add();
                    destinationSheet = workbook.Worksheets[newIndex];
                    destinationSheet.Name = "Destination";
                    Console.WriteLine("Destination worksheet not found. Created a new worksheet named 'Destination'.");
                }

                // Define the column indexes (zero‑based).
                // Example: copy column A (index 0) from source to column B (index 1) in destination.
                int sourceColumnIndex = 0;      // Column A
                int destinationColumnIndex = 1; // Column B

                // -----------------------------------------------------------------
                // 1. Copy the column data, formulas, formatting, and data types.
                // -----------------------------------------------------------------
                // The Cells collection provides an overload that copies a column
                // from one worksheet to another while preserving data types.
                destinationSheet.Cells.CopyColumn(sourceSheet.Cells, sourceColumnIndex, destinationColumnIndex);

                // ---------------------------------------------------------------
                // 2. Preserve the column width.
                // ---------------------------------------------------------------
                // Get the width of the source column (in characters).
                double sourceColumnWidth = sourceSheet.Cells.GetColumnWidth(sourceColumnIndex);
                // Apply the same width to the destination column.
                destinationSheet.Cells.SetColumnWidth(destinationColumnIndex, sourceColumnWidth);

                // ---------------------------------------------------------------
                // 3. (Optional) Preserve row heights for rows that contain data.
                // ---------------------------------------------------------------
                // If you also need to keep row heights, iterate through the used rows.
                int maxRow = Math.Max(sourceSheet.Cells.MaxDataRow, destinationSheet.Cells.MaxDataRow);
                for (int row = 0; row <= maxRow; row++)
                {
                    // Get the height of the source row.
                    double sourceRowHeight = sourceSheet.Cells.GetRowHeight(row);
                    // Apply it to the destination row.
                    destinationSheet.Cells.SetRowHeight(row, sourceRowHeight);
                }

                // Save the modified workbook.
                workbook.Save(outputFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Column copied successfully. Output saved to '{outputFilePath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while copying the column:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
