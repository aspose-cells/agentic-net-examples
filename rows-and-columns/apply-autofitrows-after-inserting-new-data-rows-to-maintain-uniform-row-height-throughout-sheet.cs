// Title: Insert rows, auto‑fit and set uniform row height in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells insert rows and apply same row height to all rows | How to auto‑fit rows after adding new rows with Aspose.Cells .NET | Set uniform pixel row height after inserting rows in Excel using Aspose.Cells | Aspose.Cells example for populating multi‑line cells and auto‑fitting rows | Apply maximum row height to every row in a workbook with Aspose.Cells
// Tags: insert rows Aspose.Cells C# | auto-fit rows Aspose.Cells | uniform row height Aspose.Cells | set row height pixel Aspose.Cells | populate multi-line cell Aspose.Cells | save workbook xlsx Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AutoFitRowsDemo
{
    // Loads an existing workbook, inserts a specified number of rows after a given index, fills the new rows with single‑line and multi‑line text, auto‑fits all rows, calculates the tallest row height in pixels, applies that height uniformly to every row, and saves the result as an XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // args[0] - path to the source Excel file (must exist)
            // args[1] - path where the modified workbook will be saved
            // args[2] - zero‑based index of the row after which new rows will be inserted
            // args[3] - number of rows to insert
            if (args.Length < 4)
            {
                Console.WriteLine("Usage: AutoFitRowsDemo <inputFile> <outputFile> <insertAfterRowIndex> <rowsToInsert>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!int.TryParse(args[2], out int insertAfterRow))
            {
                Console.WriteLine("Error: insertAfterRowIndex must be an integer.");
                return;
            }

            if (!int.TryParse(args[3], out int rowsToInsert) || rowsToInsert <= 0)
            {
                Console.WriteLine("Error: rowsToInsert must be a positive integer.");
                return;
            }

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure the output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating output directory: {ex.Message}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0]; // work with the first worksheet
                Cells cells = sheet.Cells;

                // Determine the index where new rows will start
                int startRow = insertAfterRow + 1;

                // Insert the required number of rows
                cells.InsertRows(startRow, rowsToInsert);
                Console.WriteLine($"Inserted {rowsToInsert} rows starting at index {startRow}.");

                // Populate the newly inserted rows with sample data
                // Column A gets a simple string, column B gets a multi‑line string
                for (int i = 0; i < rowsToInsert; i++)
                {
                    int currentRow = startRow + i;
                    cells[currentRow, 0].PutValue($"Row {currentRow + 1} – Sample text");
                    cells[currentRow, 1].PutValue($"Multi‑line\nData for row {currentRow + 1}\nLine 3");
                }
                Console.WriteLine("Populated new rows with sample data.");

                // Auto‑fit all rows in the worksheet (including the newly added ones)
                sheet.AutoFitRows();
                Console.WriteLine("AutoFitRows executed.");

                // Determine the maximum row height (in pixels) after autofit
                double maxHeight = 0;
                int maxRowIndex = cells.MaxDataRow;
                // If the sheet is empty, MaxDataRow returns -1; handle that case
                if (maxRowIndex < 0) maxRowIndex = rowsToInsert - 1;

                for (int r = 0; r <= maxRowIndex; r++)
                {
                    double height = cells.GetRowHeightPixel(r);
                    if (height > maxHeight)
                        maxHeight = height;
                }

                // Apply the maximum height to all rows (convert to int as SetRowHeightPixel expects int)
                int maxHeightInt = (int)Math.Ceiling(maxHeight);
                for (int r = 0; r <= maxRowIndex; r++)
                {
                    cells.SetRowHeightPixel(r, maxHeightInt);
                }
                Console.WriteLine($"Uniform row height applied: {maxHeightInt} pixels.");

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
