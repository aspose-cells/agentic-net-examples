// Title: Remove named ranges that reference cells outside the worksheet's used range with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells delete named range that exceeds worksheet used area | how to filter out-of-bounds named ranges in an Excel workbook using Aspose.Cells | Aspose.Cells check if named range is outside MaxDataRow MaxDataColumn before removal | remove invalid named ranges from workbook with Aspose.Cells C# example | iterate NameCollection backwards to safely delete named ranges Aspose.Cells
// Tags: remove out-of-bounds named ranges Aspose.Cells | named range bounds validation Aspose.Cells | worksheet used range detection Aspose.Cells | iterate NameCollection backwards Aspose.Cells | GetRange null handling Aspose.Cells | C# Excel named range cleanup Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

// The C# program loads an Excel workbook with Aspose.Cells, iterates the workbook's NameCollection in reverse, obtains each named range via GetRange, calculates its absolute start and end rows/columns, compares them to the worksheet's MaxDataRow and MaxDataColumn, and removes any named range that extends beyond the used range before saving the updated file.
class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths (adjust as needed)
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Access the collection of named ranges (both workbook‑ and worksheet‑scoped)
            NameCollection names = workbook.Worksheets.Names;

            // Iterate backwards so that removal does not affect the loop index
            for (int i = names.Count - 1; i >= 0; i--)
            {
                Name namedRange = names[i];

                // Try to obtain the Range object that the name refers to.
                // GetRange() returns null if the reference cannot be resolved as a range.
                AsposeRange range = namedRange.GetRange();

                if (range == null)
                {
                    // Not a cell range (could be a formula, constant, etc.) – skip it.
                    continue;
                }

                // Determine the worksheet that contains the range
                Worksheet sheet = range.Worksheet;

                // Calculate the absolute start/end rows and columns of the named range.
                int startRow = range.FirstRow;                     // zero‑based
                int startColumn = range.FirstColumn;               // zero‑based
                int endRow = startRow + range.RowCount - 1;
                int endColumn = startColumn + range.ColumnCount - 1;

                // Determine the used range of the worksheet
                int maxUsedRow = sheet.Cells.MaxDataRow;           // zero‑based index of the last used row
                int maxUsedColumn = sheet.Cells.MaxDataColumn;     // zero‑based index of the last used column

                // Determine whether any part of the named range lies outside the used range.
                bool outsideUsedRange = endRow > maxUsedRow || endColumn > maxUsedColumn;

                if (outsideUsedRange)
                {
                    Console.WriteLine($"Removing named range \"{namedRange.Text}\" from sheet \"{sheet.Name}\" " +
                                      $"(Refers to rows {startRow}-{endRow}, cols {startColumn}-{endColumn}) " +
                                      $"which exceeds used range rows 0-{maxUsedRow}, cols 0-{maxUsedColumn}.");

                    // Remove the named range.
                    names.RemoveAt(i);
                }
            }

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Processing complete. Modified workbook saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
