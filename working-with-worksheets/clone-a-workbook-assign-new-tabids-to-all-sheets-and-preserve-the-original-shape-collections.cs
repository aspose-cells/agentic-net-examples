using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookCloneWithTabId
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: WorkbookCloneWithTabId <inputWorkbookPath> [outputWorkbookPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length >= 2 ? args[1] : "ClonedWorkbook.xlsx";

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the original workbook
                Workbook originalWorkbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" with {originalWorkbook.Worksheets.Count} worksheet(s).");

                // Create a new workbook and copy the original content (deep copy)
                Workbook clonedWorkbook = new Workbook();
                clonedWorkbook.Copy(originalWorkbook);
                Console.WriteLine("Workbook cloned successfully.");

                // Assign new TabId values to each worksheet in the cloned workbook
                // Start from a high base to avoid collision with existing IDs
                int tabIdBase = 1000;
                for (int i = 0; i < clonedWorkbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = clonedWorkbook.Worksheets[i];
                    int newTabId = tabIdBase + i;
                    sheet.TabId = newTabId;
                    Console.WriteLine($"Worksheet \"{sheet.Name}\" assigned new TabId: {newTabId}");
                }

                // Verify that shape collections are preserved after cloning
                bool shapesPreserved = true;
                int sheetCount = Math.Min(originalWorkbook.Worksheets.Count, clonedWorkbook.Worksheets.Count);
                for (int i = 0; i < sheetCount; i++)
                {
                    int originalShapeCount = originalWorkbook.Worksheets[i].Shapes.Count;
                    int clonedShapeCount = clonedWorkbook.Worksheets[i].Shapes.Count;

                    if (originalShapeCount != clonedShapeCount)
                    {
                        shapesPreserved = false;
                        Console.WriteLine($"Warning: Shape count mismatch on sheet index {i} (Original: {originalShapeCount}, Cloned: {clonedShapeCount}).");
                    }
                }

                if (shapesPreserved)
                {
                    Console.WriteLine("All shape collections were preserved during cloning.");
                }

                // Save the cloned workbook
                clonedWorkbook.Save(outputPath);
                Console.WriteLine($"Cloned workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}