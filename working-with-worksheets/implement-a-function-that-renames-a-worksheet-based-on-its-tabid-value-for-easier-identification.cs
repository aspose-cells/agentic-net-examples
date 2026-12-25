using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsRenameByTabId
{
    class Program
    {
        /// <summary>
        /// Renames the given worksheet using its TabId.
        /// The new name will be in the format "Sheet_{TabId}".
        /// If a name conflict occurs, a numeric suffix is appended to make it unique.
        /// </summary>
        /// <param name="worksheet">The worksheet to rename.</param>
        /// <param name="existingNames">Set of names already used in the workbook (for conflict detection).</param>
        private static void RenameWorksheetByTabId(Worksheet worksheet, HashSet<string> existingNames)
        {
            if (worksheet == null) throw new ArgumentNullException(nameof(worksheet));

            int tabId = worksheet.TabId;
            string baseName = $"Sheet_{tabId}";
            string newName = baseName;
            int suffix = 1;

            // Ensure the name is unique within the workbook and respects Excel's 31‑character limit
            while (existingNames.Contains(newName) || newName.Length > 31)
            {
                // Trim base name if necessary to keep total length <= 31
                int maxBaseLength = 31 - suffix.ToString().Length - 1; // for '_' separator
                string trimmedBase = baseName;
                if (trimmedBase.Length > maxBaseLength)
                {
                    trimmedBase = trimmedBase.Substring(0, maxBaseLength);
                }
                newName = $"{trimmedBase}_{suffix}";
                suffix++;
            }

            worksheet.Name = newName;
            existingNames.Add(newName);
            Console.WriteLine($"Worksheet with TabId {tabId} renamed to \"{newName}\".");
        }

        /// <summary>
        /// Demonstrates renaming all worksheets in a workbook based on their TabId.
        /// </summary>
        /// <param name="inputPath">Path to the source workbook.</param>
        /// <param name="outputPath">Path where the modified workbook will be saved.</param>
        private static void ProcessWorkbook(string inputPath, string outputPath)
        {
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                // Create a sample workbook with three sheets and custom TabIds
                Workbook sample = new Workbook();
                sample.Worksheets[0].Name = "Original1";
                sample.Worksheets[0].TabId = 101;

                Worksheet ws2 = sample.Worksheets.Add("Original2");
                ws2.TabId = 202;

                Worksheet ws3 = sample.Worksheets.Add("Original3");
                ws3.TabId = 303;

                sample.Save(inputPath);
                Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
            }

            // Load the workbook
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

            // Keep track of names to avoid duplicates
            HashSet<string> existingNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (Worksheet ws in workbook.Worksheets)
            {
                existingNames.Add(ws.Name);
            }

            // Rename each worksheet based on its TabId
            foreach (Worksheet ws in workbook.Worksheets)
            {
                try
                {
                    RenameWorksheetByTabId(ws, existingNames);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error renaming worksheet \"{ws.Name}\": {ex.Message}");
                }
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with renamed sheets to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook to \"{outputPath}\": {ex.Message}");
            }
        }

        static void Main(string[] args)
        {
            // Expected arguments: [inputFile] [outputFile]
            string inputFile;
            string outputFile;

            if (args.Length >= 2)
            {
                inputFile = args[0];
                outputFile = args[1];
            }
            else
            {
                // Default file names in the current directory
                inputFile = Path.Combine(Directory.GetCurrentDirectory(), "input.xlsx");
                outputFile = Path.Combine(Directory.GetCurrentDirectory(), "output.xlsx");
                Console.WriteLine("Usage: AsposeCellsRenameByTabId.exe <inputFile> <outputFile>");
                Console.WriteLine($"No arguments supplied. Falling back to default files:");
                Console.WriteLine($"  Input : {inputFile}");
                Console.WriteLine($"  Output: {outputFile}");
            }

            ProcessWorkbook(inputFile, outputFile);
        }
    }
}