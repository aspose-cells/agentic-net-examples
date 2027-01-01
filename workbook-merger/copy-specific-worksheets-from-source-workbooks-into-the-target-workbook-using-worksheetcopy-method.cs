using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Expected arguments:
        // args[0] - path to the target workbook that will be created
        // args[1] - source workbook path
        // args[2] - worksheet name or zero‑based index to copy from the source workbook
        // Additional pairs of (sourcePath, worksheetIdentifier) may follow.
        if (args.Length < 3 || args.Length % 2 == 0)
        {
            Console.WriteLine("Usage:");
            Console.WriteLine("  Program.exe <TargetOutputPath> <SourceWorkbook1> <WorksheetNameOrIndex1> [<SourceWorkbook2> <WorksheetNameOrIndex2> ...]");
            Console.WriteLine("Example:");
            Console.WriteLine("  Program.exe Merged.xlsx Book1.xlsx Sheet1 Book2.xlsx 0");
            return;
        }

        string targetPath = args[0];

        // Create an empty target workbook and remove the default sheet.
        Workbook targetWorkbook = new Workbook();
        targetWorkbook.Worksheets.Clear();

        for (int i = 1; i < args.Length; i += 2)
        {
            string sourcePath = args[i];
            string sheetIdentifier = args[i + 1];

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"[Error] Source file not found: {sourcePath}");
                continue;
            }

            try
            {
                // Load the source workbook.
                Workbook sourceWb = new Workbook(sourcePath);
                Worksheet sourceWs = null;

                // Determine whether the identifier is an index or a name.
                if (int.TryParse(sheetIdentifier, out int sheetIdx))
                {
                    if (sheetIdx < 0 || sheetIdx >= sourceWb.Worksheets.Count)
                    {
                        Console.WriteLine($"[Error] Invalid worksheet index {sheetIdx} for file \"{sourcePath}\".");
                        continue;
                    }
                    sourceWs = sourceWb.Worksheets[sheetIdx];
                }
                else
                {
                    // Find worksheet by name (case‑insensitive).
                    sourceWs = sourceWb.Worksheets.FirstOrDefault(ws =>
                        string.Equals(ws.Name, sheetIdentifier, StringComparison.OrdinalIgnoreCase));

                    if (sourceWs == null)
                    {
                        Console.WriteLine($"[Error] Worksheet \"{sheetIdentifier}\" not found in file \"{sourcePath}\".");
                        continue;
                    }
                }

                // Add a new blank worksheet to the target workbook.
                int destIndex = targetWorkbook.Worksheets.Add();
                Worksheet destWs = targetWorkbook.Worksheets[destIndex];

                // Build a unique name for the destination worksheet.
                string baseName = $"{Path.GetFileNameWithoutExtension(sourcePath)}_{sourceWs.Name}";
                string uniqueName = baseName;
                int duplicateCounter = 1;
                while (targetWorkbook.Worksheets.Any(ws => ws.Name.Equals(uniqueName, StringComparison.OrdinalIgnoreCase)))
                {
                    uniqueName = $"{baseName}_{duplicateCounter++}";
                }
                destWs.Name = uniqueName;

                // Copy the source worksheet into the newly created destination worksheet.
                destWs.Copy(sourceWs);

                Console.WriteLine($"[Success] Copied \"{sourceWs.Name}\" from \"{sourcePath}\" to target as \"{destWs.Name}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Exception] While processing \"{sourcePath}\": {ex.Message}");
            }
        }

        // Save the merged workbook.
        try
        {
            targetWorkbook.Save(targetPath);
            Console.WriteLine($"[Info] Target workbook saved to \"{targetPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"[Error] Failed to save target workbook: {ex.Message}");
        }
    }
}