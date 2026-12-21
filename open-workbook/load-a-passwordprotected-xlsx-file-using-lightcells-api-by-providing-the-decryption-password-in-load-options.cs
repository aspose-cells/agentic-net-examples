// Title: Load a password‑protected XLSX workbook in C# with Aspose.Cells LoadOptions (without enabling LightCells mode)
// Common Searches: C# Aspose.Cells load encrypted XLSX file using LoadOptions password | How to open a password protected Excel workbook with Aspose.Cells in .NET | Load a protected .xlsx in Aspose.Cells without activating LightCells | Aspose.Cells LoadOptions Password property example for encrypted workbook | Read worksheet count from a password protected XLSX using Aspose.Cells C# | Verify file existence before loading encrypted Excel with Aspose.Cells
// Tags: Aspose.Cells LoadOptions password | C# load encrypted XLSX workbook | Aspose.Cells workbook constructor with LoadOptions | Open password protected Excel file Aspose.Cells | LoadOptions for encrypted Excel in .NET | LightCells API compatibility without activation

using System;
using System.IO;
using Aspose.Cells;

// The example checks that the protected.xlsx file exists, creates a LoadOptions object for the Xlsx format with the Password property set, and loads the workbook via the Workbook constructor. It then prints the total worksheet count and handles any exceptions. A LightCellsDataProvider class is defined for reference but not used in this scenario.
class Program
{
    static void Main()
    {
        const string inputPath = "protected.xlsx";
        const string password = "myPassword";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: File \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Configure load options with the password (LightCells mode omitted for compatibility)
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
            {
                Password = password
            };

            // Load the workbook using the specified load options
            Workbook workbook = new Workbook(inputPath, loadOptions);

            // Workbook is now loaded and can be used normally
            Console.WriteLine($"Workbook loaded successfully. Total worksheets: {workbook.Worksheets.Count}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred while loading the workbook: {ex.Message}");
        }
    }
}

// LightCellsDataProvider implementation (kept for reference; not used in this example)
class ConsolePrintingLightCellsDataProvider : LightCellsDataProvider
{
    // Indicates whether string values should be gathered.
    public bool IsGatherString() => true;

    // Process all cells in the current row.
    public int NextCell() => -1;

    // Process all rows in the current sheet.
    public int NextRow() => -1;

    // Called for each cell that is read.
    public void StartCell(Cell cell)
    {
        Console.WriteLine($"{cell.Name}: {cell.Value}");
    }

    // Called at the beginning of each row.
    public void StartRow(Row row)
    {
        // No per‑row handling needed.
    }

    // Called at the beginning of each sheet.
    // Return true to process the sheet; false to skip it.
    public bool StartSheet(int sheetIndex)
    {
        Console.WriteLine($"--- Processing Sheet #{sheetIndex} ---");
        return true;
    }
}
