using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Validate input arguments
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program <input.xlsx>");
            return;
        }

        string inputPath = args[0];

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: File not found -> {inputPath}");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Successfully loaded workbook: {Path.GetFileName(inputPath)}");
            Console.WriteLine($"Total worksheets: {workbook.Worksheets.Count}");
            Console.WriteLine();

            // Iterate through each worksheet and log its frozen state
            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                Worksheet worksheet = workbook.Worksheets[i];
                Console.WriteLine($"Worksheet [{i}] \"{worksheet.Name}\":");

                // Log the PaneState (indicates if panes are split/frozen)
                PaneStateType paneState = worksheet.PaneState;
                Console.WriteLine($"  PaneState: {paneState}");

                // Use GetFreezedPanes to obtain detailed freeze information
                bool hasFreeze = worksheet.GetFreezedPanes(
                    out int freezeRow,
                    out int freezeColumn,
                    out int frozenRows,
                    out int frozenColumns);

                Console.WriteLine($"  HasFreezePanes: {hasFreeze}");
                if (hasFreeze)
                {
                    Console.WriteLine($"  Freeze Position - Row Index: {freezeRow}, Column Index: {freezeColumn}");
                    Console.WriteLine($"  Frozen Rows Count: {frozenRows}, Frozen Columns Count: {frozenColumns}");
                }

                Console.WriteLine();
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An exception occurred while processing the workbook:");
            Console.WriteLine($"Message: {ex.Message}");
            Console.WriteLine($"StackTrace: {ex.StackTrace}");
        }
    }
}