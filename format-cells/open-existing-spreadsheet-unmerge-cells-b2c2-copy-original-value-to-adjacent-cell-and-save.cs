using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

class Program
{
    static void Main(string[] args)
    {
        // Paths to the input and output Excel files.
        // Adjust these paths as needed for your environment.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            // Ensure the input file exists; if not, create a sample workbook.
            if (!File.Exists(inputPath))
            {
                Workbook sampleWb = new Workbook();
                Worksheet sampleWs = sampleWb.Worksheets[0];
                Cells sampleCells = sampleWs.Cells;

                // Put a sample value in B2 and merge B2:C2.
                sampleCells["B2"].PutValue("Sample Value");
                // Merge(startRow, startColumn, totalRows, totalColumns)
                sampleWs.Cells.Merge(1, 1, 1, 2); // B2:C2

                sampleWb.Save(inputPath);
                Console.WriteLine($"Input file not found. Created sample workbook at \"{inputPath}\".");
            }

            // Load the existing workbook.
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (index 0).
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Define the range to be unmerged (B2:C2).
            string startCell = "B2";
            string endCell = "C2";

            // Retrieve the original value from the merged cell (top‑left cell).
            Cell mergedCell = cells[startCell];
            object originalValue = mergedCell.Value;

            // Check if the start cell is actually merged.
            if (!mergedCell.IsMerged)
            {
                Console.WriteLine($"Cell {startCell} is not merged. No unmerge operation will be performed.");
            }
            else
            {
                // Create the range object and unmerge it.
                AsposeRange range = cells.CreateRange(startCell, endCell);
                range.UnMerge();
                Console.WriteLine($"Unmerged cells {startCell}:{endCell}.");
            }

            // Determine the adjacent cell to copy the original value (D2).
            string adjacentCellAddress = "D2";
            Cell adjacentCell = cells[adjacentCellAddress];
            adjacentCell.PutValue(originalValue);
            Console.WriteLine($"Copied original value \"{originalValue}\" to cell {adjacentCellAddress}.");

            // Ensure the output directory exists.
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}