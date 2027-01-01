using System;
using System.IO;
using Aspose.Cells;

namespace ChartCopyUtility
{
    class Program
    {
        /// <summary>
        /// Copies all chart shapes from a source workbook to a destination workbook while preserving their formatting.
        /// The utility expects two command‑line arguments:
        ///   1. Path to the source Excel file.
        ///   2. Path where the destination Excel file will be saved.
        /// If arguments are omitted, default file names "source.xlsx" and "destination.xlsx" are used.
        /// </summary>
        static void Main(string[] args)
        {
            // Resolve input and output file paths
            string sourcePath = args.Length > 0 ? args[0] : "source.xlsx";
            string destinationPath = args.Length > 1 ? args[1] : "destination.xlsx";

            try
            {
                // Verify source file exists
                if (!File.Exists(sourcePath))
                {
                    Console.Error.WriteLine($"Source file not found: {sourcePath}");
                    Environment.Exit(1);
                }

                // Load the source workbook
                Console.WriteLine($"Loading source workbook: {sourcePath}");
                Workbook sourceWorkbook = new Workbook(sourcePath);

                // Create a new empty workbook for the destination
                Console.WriteLine("Creating destination workbook.");
                Workbook destinationWorkbook = new Workbook();

                // Remove the default worksheet that Aspose.Cells creates automatically
                destinationWorkbook.Worksheets.Clear();

                // Iterate through each worksheet in the source workbook
                foreach (Worksheet srcSheet in sourceWorkbook.Worksheets)
                {
                    try
                    {
                        // Add a new empty worksheet to the destination workbook
                        int newIndex = destinationWorkbook.Worksheets.Add();
                        Worksheet destSheet = destinationWorkbook.Worksheets[newIndex];

                        // Copy the entire worksheet (including data, charts, and formatting)
                        srcSheet.Copy(destSheet);

                        // Preserve the original worksheet name
                        destSheet.Name = srcSheet.Name;

                        Console.WriteLine($"Copied worksheet \"{srcSheet.Name}\" (index {srcSheet.Index}) to destination (index {newIndex}).");
                    }
                    catch (Exception exSheet)
                    {
                        Console.Error.WriteLine($"Failed to copy worksheet \"{srcSheet.Name}\": {exSheet.Message}");
                    }
                }

                // Save the destination workbook
                Console.WriteLine($"Saving destination workbook to: {destinationPath}");
                destinationWorkbook.Save(destinationPath, SaveFormat.Xlsx);

                Console.WriteLine("Chart copy operation completed successfully.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.Error.WriteLine("An error occurred while copying charts:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}