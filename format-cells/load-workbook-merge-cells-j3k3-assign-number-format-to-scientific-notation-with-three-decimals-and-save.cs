// Title: How to merge cells J3:K3 and set a three‑decimal scientific number format with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# merge J3 K3 and format as scientific notation 0.000E+00 | C# code to apply a custom scientific number format to a merged cell using Aspose.Cells | Saving an Excel workbook after merging cells and applying a number style with Aspose.Cells .NET | Create a range, merge cells, then apply a custom style in Aspose.Cells C# example | Set three‑decimal scientific format for a merged cell in an Aspose.Cells workbook
// Tags: merge J3 K3 Aspose.Cells | scientific notation custom format Aspose.Cells | apply style to merged cell Aspose.Cells | save workbook XLSX Aspose.Cells | create and merge range Aspose.Cells | custom number format 0.000E+00 Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The C# program loads an Excel workbook, merges the range J3:K3 on the first worksheet, applies a custom scientific notation format (0.000E+00) to the merged cell, and saves the result as an XLSX file.
class Program
{
    static void Main(string[] args)
    {
        // Expected arguments: <inputFilePath> <outputFilePath>
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program <inputFilePath> <outputFilePath>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file not found: \"{inputPath}\"");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (index 0).
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Merge cells J3:K3 (row index 2, column index 9, 1 row, 2 columns).
            // Use positional arguments; named parameters are not supported.
            Aspose.Cells.Range mergeRange = cells.CreateRange(2, 9, 1, 2);
            mergeRange.Merge();

            // Create a style with scientific notation (three decimal places).
            Style sciStyle = workbook.CreateStyle();
            sciStyle.Custom = "0.000E+00";

            // Apply the style to the merged cell (first cell of the range).
            cells["J3"].SetStyle(sciStyle);

            // Ensure the output directory exists.
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the modified workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook processed successfully. Saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
