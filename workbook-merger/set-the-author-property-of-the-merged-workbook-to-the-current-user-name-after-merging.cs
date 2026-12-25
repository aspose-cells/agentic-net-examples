using System;
using System.IO;
using Aspose.Cells;

namespace MergeWorkbooksExample
{
    class Program
    {
        /// <summary>
        /// Merges multiple Excel workbooks into a single workbook and sets the write‑protection author
        /// to the current Windows user name.
        /// </summary>
        /// <param name="args">
        /// Optional command‑line arguments. If supplied, each argument is treated as a path to a source workbook.
        /// If no arguments are provided, the program looks for "book1.xlsx" and "book2.xlsx" in the executable folder.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Determine source files
                string[] sourceFiles;
                if (args != null && args.Length > 0)
                {
                    sourceFiles = args;
                }
                else
                {
                    // Default demo files (must exist in the same folder as the executable)
                    sourceFiles = new[] { "book1.xlsx", "book2.xlsx" };
                }

                // Validate source files
                foreach (var file in sourceFiles)
                {
                    if (!File.Exists(file))
                    {
                        Console.WriteLine($"Error: Source file \"{file}\" does not exist.");
                        return;
                    }
                }

                // Load the first workbook – it will become the merged workbook
                Workbook mergedWorkbook = new Workbook(sourceFiles[0]);

                // Append the remaining workbooks
                for (int i = 1; i < sourceFiles.Length; i++)
                {
                    try
                    {
                        Workbook src = new Workbook(sourceFiles[i]);

                        // Copy each worksheet from the source workbook into the merged workbook
                        foreach (Worksheet srcSheet in src.Worksheets)
                        {
                            // Add a new empty worksheet to the merged workbook
                            int newIndex = mergedWorkbook.Worksheets.Add();
                            Worksheet destSheet = mergedWorkbook.Worksheets[newIndex];

                            // Copy the source worksheet's content into the new worksheet
                            destSheet.Copy(srcSheet);

                            // Preserve the original sheet name (make it unique if necessary)
                            destSheet.Name = srcSheet.Name;
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to process \"{sourceFiles[i]}\": {ex.Message}");
                    }
                }

                // Set the author of the write‑protection settings to the current user name
                string currentUser = Environment.UserName;
                mergedWorkbook.Settings.WriteProtection.Author = currentUser;

                // Save the merged workbook
                string outputPath = "merged.xlsx";
                mergedWorkbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully merged {sourceFiles.Length} workbook(s) into \"{outputPath}\".");
                Console.WriteLine($"Write‑protection author set to: {currentUser}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}