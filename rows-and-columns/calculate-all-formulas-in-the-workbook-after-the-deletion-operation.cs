// Title: How to delete a specific row and recalculate all formulas in an Excel workbook using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells delete row and recalculate workbook formulas | Aspose.Cells recalculate all formulas after removing a row in .NET | Update Excel formula results after row deletion with Aspose.Cells | Programmatically delete a worksheet row and refresh formulas using Aspose.Cells in C# | Aspose.Cells calculate formulas after row removal from a worksheet
// Tags: Workbook.CalculateFormula method | Cells.DeleteRow operation | Aspose.Cells formula refresh after row removal | C# Excel workbook row deletion | Aspose.Cells .xlsx save after recalculation

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFormulaRecalcAfterDeletion
{
    // This C# example loads an Excel file with Aspose.Cells, optionally selects a worksheet, deletes a specified row using Cells.DeleteRow, triggers Workbook.CalculateFormula to recalculate every formula across all worksheets, and saves the updated workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: AsposeCellsFormulaRecalcAfterDeletion <inputFile> <outputFile> [worksheetIndex] [rowIndexToDelete]");
                    return;
                }

                string inputPath = args[0];
                string outputPath = args[1];
                int worksheetIndex = args.Length > 2 ? int.Parse(args[2]) : 0;
                int rowToDelete = args.Length > 3 ? int.Parse(args[3]) : 1; // delete second row by default

                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded. Worksheets count: {workbook.Worksheets.Count}");

                // Ensure the requested worksheet exists
                if (worksheetIndex < 0 || worksheetIndex >= workbook.Worksheets.Count)
                {
                    Console.WriteLine($"Error: Worksheet index {worksheetIndex} is out of range.");
                    return;
                }

                Worksheet sheet = workbook.Worksheets[worksheetIndex];
                Console.WriteLine($"Operating on worksheet \"{sheet.Name}\" (index {worksheetIndex}).");

                // Display a sample of formula cells before deletion
                Console.WriteLine("\nFormulas before deletion:");
                foreach (Cell cell in sheet.Cells)
                {
                    if (!string.IsNullOrEmpty(cell.Formula))
                    {
                        Console.WriteLine($"{cell.Name}: {cell.Formula} => {cell.Value}");
                    }
                }

                // Delete the specified row
                if (rowToDelete < 0 || rowToDelete >= sheet.Cells.MaxDataRow + 1)
                {
                    Console.WriteLine($"Warning: Row index {rowToDelete} is outside the used range. No row will be deleted.");
                }
                else
                {
                    sheet.Cells.DeleteRow(rowToDelete);
                    Console.WriteLine($"\nDeleted row {rowToDelete} from worksheet \"{sheet.Name}\".");
                }

                // Recalculate all formulas in the entire workbook
                // This method walks through every worksheet and updates formula results.
                workbook.CalculateFormula();
                Console.WriteLine("\nAll formulas have been recalculated after the deletion.");

                // Display the same formulas after recalculation to show updated values
                Console.WriteLine("\nFormulas after recalculation:");
                foreach (Cell cell in sheet.Cells)
                {
                    if (!string.IsNullOrEmpty(cell.Formula))
                    {
                        Console.WriteLine($"{cell.Name}: {cell.Formula} => {cell.Value}");
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nModified workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
