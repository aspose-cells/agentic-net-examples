// Title: How to apply the Outline layout to every PivotTable in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells loop through all worksheets and set outline form for each pivot table | programmatically change pivot table layout to outline in a workbook with Aspose.Cells | refresh and recalculate pivot tables after applying outline layout using Aspose.Cells .NET | apply ShowInOutlineForm to all pivot tables in an Excel file with C# | update display style of every pivot table to outline via Aspose.Cells API
// Tags: Aspose.Cells pivot table outline layout C# | iterate workbook worksheets pivot tables Aspose.Cells | refresh pivot table data Aspose.Cells | apply ShowInOutlineForm to pivot tables | process all worksheets pivot tables Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example loads an Excel workbook with Aspose.Cells, iterates through each worksheet and its PivotTableCollection, applies the Outline layout using ShowInOutlineForm, refreshes and recalculates each pivot table, and saves the updated file.
class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed
        string inputFile = "input.xlsx";
        string outputFile = "output.xlsx";

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputFile);

            // Iterate through every worksheet in the workbook
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Get the collection of pivot tables on the current worksheet
                PivotTableCollection pivotTables = sheet.PivotTables;

                // Process each pivot table
                for (int i = 0; i < pivotTables.Count; i++)
                {
                    PivotTable pivot = pivotTables[i];

                    // Apply the Outline layout
                    pivot.ShowInOutlineForm();

                    // Refresh the pivot table data and recalculate
                    pivot.RefreshData();
                    pivot.CalculateData();
                }
            }

            // Save the modified workbook
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            // Report any errors that occur
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
