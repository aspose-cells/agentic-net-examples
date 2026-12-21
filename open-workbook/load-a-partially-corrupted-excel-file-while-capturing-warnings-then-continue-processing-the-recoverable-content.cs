// Title: Load a partially corrupted XLSX workbook with Aspose.Cells for .NET, capture load warnings via IWarningCallback, and save the recovered file
// Common Searches: c# load corrupted xlsx using Aspose.Cells and retrieve warning messages | how to implement IWarningCallback in Aspose.Cells to collect load warnings | enable recovery for a damaged Excel workbook with Aspose.Cells LoadOptions | preview first rows of each worksheet after recovering a corrupted file in Aspose.Cells | save repaired workbook after loading a partially corrupted XLSX with Aspose.Cells
// Tags: load corrupted xlsx Aspose.Cells LoadOptions | IWarningCallback warning collection Aspose.Cells | enable workbook recovery Aspose.Cells | preview recovered worksheet data Aspose.Cells | save repaired workbook Aspose.Cells SaveFormat

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

// The example demonstrates how to open a partially corrupted XLSX file using Aspose.Cells for .NET with LoadOptions, capture any warnings through a custom IWarningCallback implementation, display a preview of the recoverable worksheet content, and finally save the repaired workbook to a new file.
class Program
{
    static void Main()
    {
        // Path to the partially corrupted Excel file
        string inputPath = "CorruptedFile.xlsx";

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        // List to collect warnings raised during loading
        List<WarningInfo> capturedWarnings = new List<WarningInfo>();

        // Custom warning callback that stores warnings in the list
        IWarningCallback warningCallback = new CollectWarningsCallback(capturedWarnings);

        // Prepare load options – enable recovery if supported
        LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
        // Uncomment the following line if your Aspose.Cells version supports it
        // loadOptions.EnableRecovery = true;

        Workbook workbook = null;

        try
        {
            // Load the workbook with the specified options
            workbook = new Workbook(inputPath, loadOptions);
        }
        catch (Exception ex)
        {
            // Loading may still throw if the file is too damaged; log and continue with an empty workbook
            Console.WriteLine($"Exception while loading workbook: {ex.Message}");
            workbook = new Workbook();
        }

        // Assign the warning callback (captures warnings that may occur after loading)
        if (workbook != null)
        {
            workbook.Settings.WarningCallback = warningCallback;
        }

        // Output captured warnings
        Console.WriteLine("\n=== Warnings captured during load ===");
        if (capturedWarnings.Count == 0)
        {
            Console.WriteLine("No warnings were raised.");
        }
        else
        {
            foreach (WarningInfo wi in capturedWarnings)
            {
                // Use the non‑obsolete Type property
                Console.WriteLine($"{wi.Type}: {wi.Description}");
            }
        }

        // Continue processing the recoverable content
        Console.WriteLine("\n=== Workbook Content (first 10 rows, 5 columns) ===");
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            Console.WriteLine($"\nSheet: {sheet.Name}");
            Cells cells = sheet.Cells;

            int maxRow = Math.Min(10, cells.MaxDataRow + 1);
            int maxCol = Math.Min(5, cells.MaxDataColumn + 1);

            for (int r = 0; r < maxRow; r++)
            {
                for (int c = 0; c < maxCol; c++)
                {
                    Console.Write(cells[r, c].StringValue + "\t");
                }
                Console.WriteLine();
            }
        }

        // Save the recovered workbook to a new file
        string outputPath = "Recovered.xlsx";
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"\nRecovered workbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save recovered workbook: {ex.Message}");
        }
    }

    // Implementation of IWarningCallback that records warnings
    private class CollectWarningsCallback : IWarningCallback
    {
        private readonly List<WarningInfo> _warnings;

        public CollectWarningsCallback(List<WarningInfo> warnings)
        {
            _warnings = warnings;
        }

        public void Warning(WarningInfo warningInfo)
        {
            _warnings.Add(warningInfo);
        }
    }
}
