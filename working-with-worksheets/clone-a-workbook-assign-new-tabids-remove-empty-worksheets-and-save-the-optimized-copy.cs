using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookOptimization
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths.
            // You can modify these paths or pass them as command‑line arguments.
            string sourcePath = args.Length > 0 ? args[0] : "source.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "optimized.xlsx";

            try
            {
                // Verify source file exists.
                if (!File.Exists(sourcePath))
                {
                    Console.Error.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                    return;
                }

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Load the source workbook.
                Workbook sourceWorkbook = new Workbook(sourcePath);
                Console.WriteLine($"Loaded workbook \"{sourcePath}\" with {sourceWorkbook.Worksheets.Count} worksheet(s).");

                // Clone the workbook by copying its contents into a new instance.
                Workbook clonedWorkbook = new Workbook();
                clonedWorkbook.Copy(sourceWorkbook);
                Console.WriteLine("Workbook cloned successfully.");

                // Assign new TabIds (sequential starting from 1).
                for (int i = 0; i < clonedWorkbook.Worksheets.Count; i++)
                {
                    Worksheet ws = clonedWorkbook.Worksheets[i];
                    ws.TabId = i + 1;
                    Console.WriteLine($"Worksheet \"{ws.Name}\" assigned TabId {ws.TabId}.");
                }

                // Remove empty worksheets.
                // Iterate backwards because removing shifts indices.
                for (int i = clonedWorkbook.Worksheets.Count - 1; i >= 0; i--)
                {
                    Worksheet ws = clonedWorkbook.Worksheets[i];
                    if (IsWorksheetEmpty(ws))
                    {
                        Console.WriteLine($"Removing empty worksheet \"{ws.Name}\" (TabId {ws.TabId}).");
                        clonedWorkbook.Worksheets.RemoveAt(i);
                    }
                }

                Console.WriteLine($"After cleanup, workbook has {clonedWorkbook.Worksheets.Count} worksheet(s).");

                // Save the optimized workbook.
                clonedWorkbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Optimized workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Determines whether a worksheet contains any data, objects, or formatting.
        /// </summary>
        private static bool IsWorksheetEmpty(Worksheet ws)
        {
            // Check for any cell data.
            if (ws.Cells.MaxDataRow > 0 || ws.Cells.MaxDataColumn > 0)
                return false;

            // Check for other content such as pictures, comments, charts, or shapes.
            if (ws.Pictures.Count > 0 || ws.Comments.Count > 0 || ws.Charts.Count > 0 || ws.Shapes.Count > 0)
                return false;

            return true;
        }
    }
}