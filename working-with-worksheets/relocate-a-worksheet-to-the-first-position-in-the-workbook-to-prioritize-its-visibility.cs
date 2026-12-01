// Title: Programmatically move a worksheet to the first tab in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: c# aspose.cells move worksheet to first tab | how to set a specific sheet as the first sheet in an Excel file using Aspose.Cells | using Worksheet.MoveTo to reorder sheets in a .NET workbook | move last worksheet to the beginning of an Excel workbook with Aspose.Cells
// Tags: Worksheet.MoveTo method Aspose.Cells | reorder Excel worksheets programmatically C# | set first worksheet Aspose.Cells .NET | change worksheet order in workbook using C# | move sheet to index 0 Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook, selects a worksheet by name (or defaults to the last sheet), moves that worksheet to the first position (index 0) using the Worksheet.MoveTo method, and saves the updated file.
class Program
{
    static void Main(string[] args)
    {
        // Default file names – can be overridden via command‑line arguments
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";
        string sheetName = null; // if null, the last worksheet will be used

        if (args.Length > 0) inputPath = args[0];
        if (args.Length > 1) outputPath = args[1];
        if (args.Length > 2) sheetName = args[2];

        try
        {
            // Verify that the input file exists
            if (!File.Exists(inputPath))
                throw new FileNotFoundException($"Input file not found: {inputPath}");

            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Determine which worksheet to move
            Worksheet worksheetToMove;
            if (!string.IsNullOrEmpty(sheetName))
            {
                // Try to get the worksheet by name
                worksheetToMove = workbook.Worksheets[sheetName];
                if (worksheetToMove == null)
                    throw new ArgumentException($"Worksheet named '{sheetName}' does not exist in the workbook.");
            }
            else
            {
                // If no name is supplied, use the last worksheet (as an example)
                if (workbook.Worksheets.Count == 0)
                    throw new InvalidOperationException("The workbook contains no worksheets.");
                worksheetToMove = workbook.Worksheets[workbook.Worksheets.Count - 1];
            }

            // Relocate the worksheet to the first position (index 0)
            worksheetToMove.MoveTo(0);

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Worksheet '{worksheetToMove.Name}' has been moved to the first position and saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
            Environment.Exit(1);
        }
    }
}
