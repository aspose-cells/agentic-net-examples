using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths.
        // If an input file is not supplied or does not exist, a new workbook will be created.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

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
                Console.WriteLine($"Failed to load workbook '{inputPath}': {ex.Message}");
                return;
            }
        }
        else
        {
            Console.WriteLine($"Input file '{inputPath}' not found. Creating a new workbook.");
            workbook = new Workbook();
        }

        // Work with the first worksheet (you can change the index or name as needed).
        Worksheet worksheet = workbook.Worksheets[0];
        worksheet.Name = "Sheet1";

        // Desired freeze pane configuration.
        // Example: freeze at cell C3 (zero‑based row 2, column 2) with 2 frozen rows and 2 frozen columns.
        int targetRow = 2;          // Row index where the split occurs.
        int targetColumn = 2;       // Column index where the split occurs.
        int frozenRows = 2;         // Number of rows to freeze.
        int frozenColumns = 2;      // Number of columns to freeze.

        // Retrieve the current freeze pane state.
        bool hasFreeze = worksheet.GetFreezedPanes(out int curRow, out int curColumn, out int curFrozenRows, out int curFrozenColumns);

        bool needFreeze = true;

        if (hasFreeze)
        {
            // Compare current state with the desired state.
            if (curRow == targetRow &&
                curColumn == targetColumn &&
                curFrozenRows == frozenRows &&
                curFrozenColumns == frozenColumns)
            {
                needFreeze = false;
                Console.WriteLine("Worksheet already has the desired frozen panes. Skipping FreezePanes call.");
            }
            else
            {
                Console.WriteLine($"Existing freeze differs (Row={curRow}, Column={curColumn}, FrozenRows={curFrozenRows}, FrozenColumns={curFrozenColumns}). Updating to desired state.");
            }
        }
        else
        {
            Console.WriteLine("Worksheet has no frozen panes. Applying new freeze configuration.");
        }

        if (needFreeze)
        {
            try
            {
                // Apply the freeze panes.
                worksheet.FreezePanes(targetRow, targetColumn, frozenRows, frozenColumns);
                Console.WriteLine($"FreezePanes applied: Row={targetRow}, Column={targetColumn}, FrozenRows={frozenRows}, FrozenColumns={frozenColumns}.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to apply FreezePanes: {ex.Message}");
                return;
            }
        }

        // Save the workbook.
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}