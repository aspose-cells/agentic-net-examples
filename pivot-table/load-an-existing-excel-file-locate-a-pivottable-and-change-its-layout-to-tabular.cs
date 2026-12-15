// Title: How to change a PivotTable to Tabular layout in an existing Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set pivot table to tabular form in existing workbook | programmatically change pivot layout to tabular using Aspose.Cells .NET | load Excel file and convert all pivot tables to tabular layout with Aspose.Cells | C# example of ShowInTabularForm method in Aspose.Cells | refresh pivot data after changing layout with Aspose.Cells
// Tags: Aspose.Cells ShowInTabularForm method | pivot table tabular layout Aspose.Cells | refresh pivot data Aspose.Cells C# | iterate worksheets pivot tables Aspose.Cells | save modified workbook Aspose.Cells Xlsx

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableLayoutChanger
{
    // The sample loads an existing XLSX workbook with Aspose.Cells, iterates through each worksheet and its PivotTables, switches each pivot to Tabular form using ShowInTabularForm(), refreshes and recalculates the pivot data, and saves the updated workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            // Adjust these paths as needed or pass them via command‑line arguments.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output_tabular.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                Environment.Exit(1);
            }

            try
            {
                // Load the workbook from the specified file.
                using (Workbook workbook = new Workbook(inputPath))
                {
                    bool anyPivotFound = false;

                    // Iterate through all worksheets and their pivot tables.
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        PivotTableCollection pivots = sheet.PivotTables;
                        for (int i = 0; i < pivots.Count; i++)
                        {
                            PivotTable pivot = pivots[i];

                            // Change the layout to Tabular form.
                            pivot.ShowInTabularForm();

                            // Refresh and recalculate the pivot data to reflect the layout change.
                            pivot.RefreshData();
                            pivot.CalculateData();

                            Console.WriteLine($"PivotTable \"{pivot.Name}\" on sheet \"{sheet.Name}\" set to Tabular form.");
                            anyPivotFound = true;
                        }
                    }

                    if (!anyPivotFound)
                    {
                        Console.WriteLine("No PivotTable objects were found in the workbook.");
                    }

                    // Save the modified workbook.
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to \"{outputPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}
