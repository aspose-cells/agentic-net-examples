// Title: Detect circular references during formula calculation with Aspose.Cells in C#
// Common Searches: Aspose.Cells C# detect circular reference when calculating formulas | How to handle circular reference exception in Aspose.Cells workbook | Prevent infinite formula loops using Aspose.Cells CalculateFormula method | C# Aspose.Cells circular reference detection settings example | Retrieve circular reference error message with Aspose.Cells .NET
// Tags: circular reference detection Aspose.Cells C# | CalculateFormula exception handling Aspose.Cells | workbook formula evaluation error Aspose.Cells | saving workbook with circular formulas Aspose.Cells | Aspose.Cells default calculation settings circular reference

using System;
using Aspose.Cells;

// The example creates a workbook, adds a circular reference (A1 = B1, B1 = A1), and calls CalculateFormula. Aspose.Cells' default calculation settings automatically detect the circular reference and throw a CellsException, which is caught and displayed. The workbook can still be saved, preserving the circular formulas.
class Program
{
    static void Main()
    {
        try
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Create a simple circular reference:
            // A1 refers to B1 and B1 refers back to A1
            cells["A1"].Formula = "=B1";
            cells["B1"].Formula = "=A1";

            // The default settings already detect circular references.
            // No additional settings are required for the current Aspose.Cells version.

            // Trigger formula calculation
            workbook.CalculateFormula();

            // If calculation succeeds (which it shouldn't with a circular reference),
            // display the resulting values.
            Console.WriteLine("A1 = " + cells["A1"].StringValue);
            Console.WriteLine("B1 = " + cells["B1"].StringValue);
        }
        catch (CellsException ex)
        {
            // Expected outcome: a circular reference detection exception
            Console.WriteLine("Circular reference detected:");
            Console.WriteLine(ex.Message);
        }
        catch (Exception ex)
        {
            // Any other unexpected errors
            Console.WriteLine("An unexpected error occurred:");
            Console.WriteLine(ex.Message);
        }

        try
        {
            // Save the workbook (optional, demonstrates that the file can still be saved)
            // The circular reference will be preserved in the file.
            string outputPath = "CircularReferenceDemo.xlsx";
            Workbook workbook = new Workbook(); // Recreate workbook to include the circular reference
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;
            cells["A1"].Formula = "=B1";
            cells["B1"].Formula = "=A1";

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Failed to save the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
