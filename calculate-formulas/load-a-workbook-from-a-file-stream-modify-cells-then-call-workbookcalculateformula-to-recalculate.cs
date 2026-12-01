// Title: Load an Excel workbook from a FileStream, edit cell values, and recalculate all formulas with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells load workbook from FileStream and recalculate formulas | how to update cell values and refresh formulas using Aspose.Cells in .NET | using Aspose.Cells CalculateFormula after modifying cells in C# | example of assigning SUM formula to a cell and recalculating with Aspose.Cells | save modified Excel file after formula calculation with Aspose.Cells C#
// Tags: load workbook from filestream Aspose.Cells | set cell values C# Aspose.Cells | assign sum formula to cell Aspose.Cells | recalculate workbook formulas Aspose.Cells | save workbook as xlsx Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example opens an existing Excel file via a FileStream, loads it into an Aspose.Cells Workbook, updates cells A1 and A2, sets a SUM formula in B1, calls Workbook.CalculateFormula() to recompute all formulas, prints the result, and saves the workbook as an XLSX file.
class Program
{
    static void Main(string[] args)
    {
        // Paths to the input and output Excel files.
        // Ensure that input.xlsx exists in the same directory as the executable or provide a full path.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
            return;
        }

        try
        {
            // Open the input file as a stream and load it into a Workbook.
            using (FileStream stream = new FileStream(inputPath, FileMode.Open, FileAccess.Read))
            {
                Workbook workbook = new Workbook(stream);

                // Access the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Modify some cells.
                worksheet.Cells["A1"].PutValue(10);
                worksheet.Cells["A2"].PutValue(20);
                worksheet.Cells["B1"].Formula = "=SUM(A1:A2)";

                // Recalculate all formulas in the workbook.
                workbook.CalculateFormula();

                // Retrieve and display the calculated result.
                Console.WriteLine($"Calculated value in B1: {worksheet.Cells["B1"].StringValue}");

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
        }
        catch (Exception ex)
        {
            // Output any unexpected errors.
            Console.WriteLine($"Exception occurred: {ex.Message}");
        }
    }
}
