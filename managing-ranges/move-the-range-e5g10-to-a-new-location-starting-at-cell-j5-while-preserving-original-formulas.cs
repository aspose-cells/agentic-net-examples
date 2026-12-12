// Title: Move Excel range E5:G10 to J5 using Aspose.Cells for .NET while preserving formulas
// Common Searches: Aspose.Cells C# move a range of cells and keep formulas | How to copy a range and clear the original cells with Aspose.Cells | Relocate Excel block E5:G10 to J5 preserving formulas using Aspose.Cells | C# Aspose.Cells copy range then delete source contents | Move cell range to new location without losing formulas in .NET
// Tags: range copy with formula preservation Aspose.Cells | move cell block to new address C# | clear source range after copy Aspose.Cells | Excel range relocation using Aspose.Cells .NET | preserve formulas when moving range Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads an existing workbook, defines the source range E5:G10 and the target range J5:L10, copies the source to the target while preserving formulas and formatting, clears the original range's contents to simulate a move, and saves the modified workbook.
class Program
{
    static void Main(string[] args)
    {
        // Paths to the input and output workbooks.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Verify that the input file exists before attempting to load it.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found.");
            return;
        }

        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
            return;
        }

        // Get the first worksheet.
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // Define source and target ranges using fully qualified Aspose.Cells.Range to avoid ambiguity.
        Aspose.Cells.Range sourceRange = cells.CreateRange("E5:G10");
        Aspose.Cells.Range targetRange = cells.CreateRange("J5:L10");

        // Copy the source range to the target range (preserves formulas, formats, etc.).
        try
        {
            sourceRange.Copy(targetRange);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during copy operation: {ex.Message}");
            return;
        }

        // Clear only the contents of the original range to achieve a "move".
        try
        {
            sourceRange.ClearContents();
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error clearing source range: {ex.Message}");
            // Continue even if clearing fails.
        }

        // Save the modified workbook.
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Range moved successfully. Output saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook \"{outputPath}\": {ex.Message}");
        }
    }
}
