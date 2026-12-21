// Title: Read the RefreshDate of a PivotTable in an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells get pivot table last refreshed timestamp | How to retrieve PivotTable RefreshDate property using Aspose.Cells | Read pivot table refresh date from .xlsx file in .NET | Aspose.Cells example to access PivotTable metadata RefreshDate | Find first PivotTable in workbook and read its refresh date with C#
// Tags: aspnet aspose.cells pivottable refreshdate | c# load workbook locate pivot table | aspose.cells refresh pivot data | read pivot table metadata c# | extract first pivot table from excel workbook

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example loads an Excel file, finds the first PivotTable across all worksheets, refreshes its data to ensure the RefreshDate is populated, and then prints the PivotTable’s RefreshDate value.
class Program
{
    static void Main(string[] args)
    {
        // Expect the first command‑line argument to be the path of an existing Excel file
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <path-to-workbook.xlsx>");
            return;
        }

        string workbookPath = args[0];

        if (!System.IO.File.Exists(workbookPath))
        {
            Console.WriteLine($"Error: File not found – \"{workbookPath}\"");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(workbookPath);

            // Locate the first PivotTable in the workbook
            PivotTable pivot = FindFirstPivotTable(workbook);
            if (pivot == null)
            {
                Console.WriteLine("No PivotTable was found in the supplied workbook.");
                return;
            }

            // Refresh the pivot so that RefreshDate is populated
            pivot.RefreshData();
            pivot.CalculateData();

            // Read and display the RefreshDate property
            DateTime refreshDate = pivot.RefreshDate;
            Console.WriteLine($"PivotTable \"{pivot.Name}\" RefreshDate: {refreshDate:u}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }

    // Helper method to return the first PivotTable found across all worksheets
    private static PivotTable FindFirstPivotTable(Workbook workbook)
    {
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            PivotTableCollection pivots = sheet.PivotTables;
            if (pivots != null && pivots.Count > 0)
            {
                return pivots[0];
            }
        }
        return null;
    }
}
