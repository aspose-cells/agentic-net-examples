using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

class Program
{
    static void Main(string[] args)
    {
        // Expect two arguments: input file path and output file path
        if (args.Length != 2)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> <output.xlsx>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file not found: '{inputPath}'.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Get the collection of all named ranges (global + worksheet‑scoped)
            NameCollection names = workbook.Worksheets.Names;

            // Iterate backwards because we may remove items while iterating
            for (int i = names.Count - 1; i >= 0; i--)
            {
                Name name = names[i];

                try
                {
                    // Obtain the Range object the name refers to.
                    // If the name does not refer to a range (e.g., a constant), GetRange returns null.
                    AsposeRange range = name.GetRange();
                    if (range == null)
                        continue; // Not a cell range – nothing to evaluate.

                    Worksheet ws = range.Worksheet;

                    // Determine the used range of the worksheet.
                    int maxUsedRow = ws.Cells.MaxDataRow;          // zero‑based index of last row with data
                    int maxUsedColumn = ws.Cells.MaxDataColumn;    // zero‑based index of last column with data

                    // Determine the extents of the named range.
                    int rangeStartRow = range.FirstRow;
                    int rangeStartColumn = range.FirstColumn;
                    int rangeEndRow = rangeStartRow + range.RowCount - 1;
                    int rangeEndColumn = rangeStartColumn + range.ColumnCount - 1;

                    // Check if any part of the named range lies outside the used range.
                    bool outsideUsedRange =
                        rangeStartRow > maxUsedRow ||
                        rangeStartColumn > maxUsedColumn ||
                        rangeEndRow > maxUsedRow ||
                        rangeEndColumn > maxUsedColumn;

                    if (outsideUsedRange)
                    {
                        Console.WriteLine($"Removing named range '{name.Text}' (refers to {name.RefersTo}) because it extends beyond the used range of worksheet '{ws.Name}'.");
                        names.RemoveAt(i);
                    }
                }
                catch (Exception innerEx)
                {
                    // Log but continue processing other names.
                    Console.WriteLine($"Error processing named range at index {i}: {innerEx.Message}");
                }
            }

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to process workbook: {ex.Message}");
        }
    }
}