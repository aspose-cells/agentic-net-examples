using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

class Program
{
    static void Main(string[] args)
    {
        // Paths to the input and output Excel files.
        // Adjust these paths as needed or pass them via command‑line arguments.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException.
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Input file '{inputPath}' not found.");
            return;
        }

        try
        {
            // Load the existing workbook.
            Workbook workbook = new Workbook(inputPath);

            // ------------------------------------------------------------
            // Step 1: Unmerge the range A1:C1 on the source worksheet.
            // ------------------------------------------------------------
            // Use the first worksheet as the source. Change the index if required.
            Worksheet sourceSheet = workbook.Worksheets[0];

            // Create a Range object that represents A1:C1.
            AsposeRange sourceRange = sourceSheet.Cells.CreateRange("A1:C1");

            // Unmerge the cells. If the range is not merged, this call has no effect.
            sourceRange.UnMerge();

            // ------------------------------------------------------------
            // Step 2: Copy the (now unmerged) content to another worksheet.
            // ------------------------------------------------------------
            // Ensure there is a destination worksheet.
            Worksheet destSheet;
            if (workbook.Worksheets.Count > 1)
            {
                destSheet = workbook.Worksheets[1];
            }
            else
            {
                // Add a new worksheet at the end of the collection.
                int newIndex = workbook.Worksheets.Add();
                destSheet = workbook.Worksheets[newIndex];
                destSheet.Name = "CopySheet";
            }

            // Create a destination range with the same address.
            AsposeRange destRange = destSheet.Cells.CreateRange("A1:C1");

            // Copy the source range (values, formulas, formatting, etc.) to the destination.
            sourceRange.Copy(destRange);

            // ------------------------------------------------------------
            // Step 3: Save the modified workbook.
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Successfully processed '{inputPath}'.");
            Console.WriteLine($"Unmerged range A1:C1 and copied its content to sheet '{destSheet.Name}'.");
            Console.WriteLine($"Saved result as '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing.
            Console.Error.WriteLine("An error occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}