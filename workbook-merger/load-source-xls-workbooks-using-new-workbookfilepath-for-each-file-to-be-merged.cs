using System;
using System.IO;
using Aspose.Cells;

namespace MergeXlsWorkbooks
{
    class Program
    {
        /// <summary>
        /// Merges multiple XLS workbooks into a single workbook.
        /// Each source workbook is loaded using the Workbook(string filePath) constructor.
        /// The merged workbook is saved as an XLS file using XlsSaveOptions.
        /// </summary>
        /// <param name="args">
        /// Command‑line arguments. Provide one or more file paths to the source XLS files.
        /// Example: MergeXlsWorkbooks.exe source1.xls source2.xls source3.xls
        /// </param>
        static void Main(string[] args)
        {
            // Validate input
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Usage: MergeXlsWorkbooks.exe <source1.xls> <source2.xls> ...");
                return;
            }

            // Verify that each supplied path exists and has .xls/.xlt extension
            foreach (var path in args)
            {
                if (!File.Exists(path))
                {
                    Console.WriteLine($"Error: File not found - {path}");
                    return;
                }

                var ext = Path.GetExtension(path);
                if (!ext.Equals(".xls", StringComparison.OrdinalIgnoreCase) &&
                    !ext.Equals(".xlt", StringComparison.OrdinalIgnoreCase))
                {
                    Console.WriteLine($"Error: Unsupported file format (only .xls/.xlt are allowed) - {path}");
                    return;
                }
            }

            // Destination workbook – start with an empty workbook (default format is Xlsx)
            Workbook mergedWorkbook = new Workbook();

            // Remove the default empty worksheet that Aspose.Cells creates automatically
            mergedWorkbook.Worksheets.Clear();

            foreach (var sourcePath in args)
            {
                try
                {
                    // Load source workbook using the constructor that accepts a file path
                    Workbook sourceWorkbook = new Workbook(sourcePath);

                    // Iterate through all worksheets in the source workbook
                    foreach (Worksheet sourceSheet in sourceWorkbook.Worksheets)
                    {
                        // Add a new empty sheet to the merged workbook
                        int newIndex = mergedWorkbook.Worksheets.Add();
                        Worksheet targetSheet = mergedWorkbook.Worksheets[newIndex];

                        // Copy the source sheet into the new sheet
                        sourceSheet.Copy(targetSheet);

                        // Build a unique name for the copied sheet
                        string baseName = sourceSheet.Name;
                        string uniqueName = $"{Path.GetFileNameWithoutExtension(sourcePath)}_{baseName}";
                        targetSheet.Name = GetUniqueSheetName(mergedWorkbook, uniqueName);
                    }

                    Console.WriteLine($"Successfully merged workbook: {sourcePath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process file '{sourcePath}'. Exception: {ex.Message}");
                    // Continue with next file rather than aborting the whole operation
                }
            }

            // Determine output file name
            string outputFile = "MergedOutput.xls";

            // Save using XlsSaveOptions to ensure the result is an XLS file
            try
            {
                XlsSaveOptions saveOptions = new XlsSaveOptions();
                mergedWorkbook.Save(outputFile, saveOptions);
                Console.WriteLine($"Merged workbook saved successfully as '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving merged workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Generates a unique worksheet name within the given workbook.
        /// If the desired name already exists, a numeric suffix is appended.
        /// </summary>
        /// <param name="workbook">The workbook to check against.</param>
        /// <param name="desiredName">The initial desired name.</param>
        /// <returns>A unique worksheet name.</returns>
        private static string GetUniqueSheetName(Workbook workbook, string desiredName)
        {
            string name = desiredName;
            int suffix = 1;
            while (workbook.Worksheets[name] != null)
            {
                name = $"{desiredName}_{suffix}";
                suffix++;
            }
            return name;
        }
    }
}