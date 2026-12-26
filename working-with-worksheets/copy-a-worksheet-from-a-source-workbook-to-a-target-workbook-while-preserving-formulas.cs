using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Paths to the source and target workbooks.
        // Adjust these paths as needed for your environment.
        string sourcePath = "source.xlsx";
        string targetPath = "target.xlsx";

        // Validate source workbook existence.
        if (!File.Exists(sourcePath))
        {
            Console.Error.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
            return;
        }

        try
        {
            // Load the source workbook.
            Workbook sourceWorkbook = new Workbook(sourcePath);

            // Load the target workbook if it exists; otherwise create a new empty workbook.
            Workbook targetWorkbook = File.Exists(targetPath) ? new Workbook(targetPath) : new Workbook();

            // Choose the worksheet to copy. Here we copy the first worksheet (index 0).
            int sourceSheetIndex = 0;
            if (sourceSheetIndex < 0 || sourceSheetIndex >= sourceWorkbook.Worksheets.Count)
            {
                Console.Error.WriteLine($"Error: Source workbook does not contain a worksheet at index {sourceSheetIndex}.");
                return;
            }

            // Perform the copy. AddCopy copies the entire worksheet, including formulas,
            // formatting, charts, and other objects.
            int copiedSheetIndex = targetWorkbook.Worksheets.AddCopy(sourceSheetIndex);

            // Optionally rename the copied sheet to avoid name collisions.
            Worksheet copiedSheet = targetWorkbook.Worksheets[copiedSheetIndex];
            string originalName = sourceWorkbook.Worksheets[sourceSheetIndex].Name;
            string newName = originalName + "_Copy";

            // Ensure the new name is unique within the target workbook.
            int suffix = 1;
            while (targetWorkbook.Worksheets.Any(ws => ws.Name.Equals(newName, StringComparison.OrdinalIgnoreCase)))
            {
                newName = $"{originalName}_Copy{suffix}";
                suffix++;
            }
            copiedSheet.Name = newName;

            // Save the target workbook.
            targetWorkbook.Save(targetPath, SaveFormat.Xlsx);
            Console.WriteLine($"Worksheet \"{originalName}\" successfully copied to \"{targetPath}\" as \"{newName}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An exception occurred during the copy operation:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}