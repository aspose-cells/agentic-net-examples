using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsMergeDemo
{
    class Program
    {
        /// <summary>
        /// Merges two Excel workbooks while preserving charts, images, and other drawing objects.
        /// The default Workbook.Combine method is used without any additional options.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the destination workbook (the workbook that will receive the content).
        /// args[1] - Path to the source workbook (the workbook whose content will be merged into the destination).
        /// args[2] - Path where the merged workbook will be saved.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args == null || args.Length < 3)
                {
                    Console.WriteLine("Usage: AsposeCellsMergeDemo <DestinationWorkbookPath> <SourceWorkbookPath> <OutputWorkbookPath>");
                    return;
                }

                string destPath = args[0];
                string sourcePath = args[1];
                string outputPath = args[2];

                // Verify that input files exist
                if (!File.Exists(destPath))
                {
                    Console.WriteLine($"Error: Destination workbook not found at '{destPath}'.");
                    return;
                }

                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Error: Source workbook not found at '{sourcePath}'.");
                    return;
                }

                // Load the destination workbook
                Workbook destWorkbook = new Workbook(destPath);
                Console.WriteLine($"Loaded destination workbook: '{destPath}' (Worksheets: {destWorkbook.Worksheets.Count})");

                // Load the source workbook
                Workbook sourceWorkbook = new Workbook(sourcePath);
                Console.WriteLine($"Loaded source workbook: '{sourcePath}' (Worksheets: {sourceWorkbook.Worksheets.Count})");

                // Combine the source workbook into the destination workbook.
                // This default behavior merges worksheets, charts, images, and other drawing objects.
                destWorkbook.Combine(sourceWorkbook);
                Console.WriteLine("Workbooks combined successfully.");

                // Save the merged workbook
                destWorkbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Merged workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output full exception details for troubleshooting
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}