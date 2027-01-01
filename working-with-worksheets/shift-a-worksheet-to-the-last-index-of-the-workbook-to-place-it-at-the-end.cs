using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Paths for the input and output Excel files.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            // Ensure an input workbook exists. If not, create a sample workbook.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");

                Workbook sample = new Workbook();
                // By default a new workbook contains one worksheet named "Sheet1".
                // Add a couple more worksheets for demonstration.
                sample.Worksheets.Add("Sheet2");
                sample.Worksheets.Add("Sheet3");

                // Populate some cells so we can see the change after moving.
                sample.Worksheets[0].Cells["A1"].PutValue("Data in Sheet1");
                sample.Worksheets[1].Cells["A1"].PutValue("Data in Sheet2");
                sample.Worksheets[2].Cells["A1"].PutValue("Data in Sheet3");

                sample.Save(inputPath);
                Console.WriteLine($"Sample workbook saved as \"{inputPath}\".");
            }

            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);
            WorksheetCollection worksheets = workbook.Worksheets;

            // Choose the worksheet to move. Here we move the worksheet named "Sheet1".
            string sheetToMoveName = "Sheet1";
            Worksheet sheetToMove = worksheets[sheetToMoveName];

            if (sheetToMove == null)
            {
                throw new InvalidOperationException($"Worksheet \"{sheetToMoveName}\" does not exist in the workbook.");
            }

            // Determine the destination index (last position).
            int destinationIndex = worksheets.Count - 1; // zero‑based index of the last sheet.

            // If the sheet is already at the last position, no action is needed.
            if (worksheets.IndexOf(sheetToMove) == destinationIndex)
            {
                Console.WriteLine($"Worksheet \"{sheetToMoveName}\" is already at the last index ({destinationIndex}).");
            }
            else
            {
                // Move the worksheet to the last index.
                sheetToMove.MoveTo(destinationIndex);
                Console.WriteLine($"Worksheet \"{sheetToMoveName}\" moved to index {destinationIndex} (last position).");
            }

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Modified workbook saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output any errors that occur.
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}