using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace SheetIdDuplicationChecker
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: source workbook path and destination workbook path
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: SheetIdDuplicationChecker <sourceWorkbookPath> <destinationWorkbookPath>");
                return;
            }

            string sourcePath = args[0];
            string destinationPath = args[1];

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file not found at '{sourcePath}'.");
                return;
            }

            if (!File.Exists(destinationPath))
            {
                Console.WriteLine($"Error: Destination file not found at '{destinationPath}'.");
                return;
            }

            try
            {
                // Load both workbooks inside using blocks for proper disposal
                using (Workbook sourceWorkbook = new Workbook(sourcePath))
                using (Workbook destWorkbook = new Workbook(destinationPath))
                {
                    // Collect existing worksheet indices from the destination workbook
                    HashSet<int> existingIndices = new HashSet<int>();
                    foreach (Worksheet ws in destWorkbook.Worksheets)
                    {
                        existingIndices.Add(ws.Index);
                    }

                    bool duplicateFound = false;

                    // Copy each worksheet from source to destination and check for index duplication
                    for (int i = 0; i < sourceWorkbook.Worksheets.Count; i++)
                    {
                        try
                        {
                            // Add a copy of the source worksheet to the destination workbook
                            int newSheetIndex = destWorkbook.Worksheets.AddCopy(i);
                            Worksheet copiedSheet = destWorkbook.Worksheets[newSheetIndex];

                            // Use the worksheet index as the identifier (SheetId is not exposed in .NET API)
                            int copiedIndex = copiedSheet.Index;

                            if (existingIndices.Contains(copiedIndex))
                            {
                                duplicateFound = true;
                                Console.WriteLine($"Duplicate index detected! Sheet '{copiedSheet.Name}' (Index={copiedIndex}) already exists in the destination workbook.");
                            }
                            else
                            {
                                Console.WriteLine($"Copied sheet '{copiedSheet.Name}' with unique Index={copiedIndex}.");
                            }

                            // Add the new index to the set for subsequent checks
                            existingIndices.Add(copiedIndex);
                        }
                        catch (Exception exCopy)
                        {
                            Console.WriteLine($"Error copying worksheet at source index {i}: {exCopy.Message}");
                        }
                    }

                    // Save the updated destination workbook
                    string outputPath = Path.Combine(
                        Path.GetDirectoryName(destinationPath) ?? Environment.CurrentDirectory,
                        Path.GetFileNameWithoutExtension(destinationPath) + "_Updated" + Path.GetExtension(destinationPath));

                    destWorkbook.Save(outputPath);
                    Console.WriteLine($"Destination workbook saved to: {outputPath}");

                    if (!duplicateFound)
                    {
                        Console.WriteLine("No duplicate worksheet indices were found after copying.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}