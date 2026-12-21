// Title: Load a saved Watch Window configuration from a text file and apply it to every worksheet using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells load watch window from a text file | How to add CellWatches to all worksheets programmatically with Aspose.Cells | Read saved watch cell addresses and apply them to an Excel workbook using Aspose.Cells .NET | Clear existing CellWatches before loading a new watch configuration in Aspose.Cells | Save an Excel workbook with restored watch window configuration using Aspose.Cells
// Tags: load watch window Aspose.Cells .NET | apply saved CellWatches to all worksheets | read watch cell addresses from text file C# | clear existing CellWatches before adding Aspose.Cells | save workbook with restored watch configuration Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WatchWindowDemo
{
    // The example demonstrates how to load an existing workbook, read a text file containing saved watch cell addresses, clear any existing CellWatches on each worksheet, add the watches from the file to every worksheet, log the loaded watches, and finally save the workbook with the restored Watch Window configuration using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as necessary or pass via command‑line arguments.
            string workbookPath = "input.xlsx";
            string watchConfigPath = "watchConfig.dat";   // file containing saved watch cell addresses (one per line)
            string outputPath = "output_with_watch.xlsx";

            // Validate input files.
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            if (!File.Exists(watchConfigPath))
            {
                Console.WriteLine($"Error: Watch configuration file not found at '{watchConfigPath}'.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook '{workbookPath}' loaded successfully.");

                // Read saved watch cell addresses (one per line).
                string[] watchLines = File.ReadAllLines(watchConfigPath);

                // Apply the watch configuration to each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    try
                    {
                        // Clear any existing watches before loading new ones.
                        sheet.CellWatches.Clear();

                        // Add watches from the configuration file.
                        foreach (string line in watchLines)
                        {
                            string cellAddress = line.Trim();
                            if (string.IsNullOrEmpty(cellAddress))
                                continue;

                            // Add the watch; Add returns the index of the new watch.
                            sheet.CellWatches.Add(cellAddress);
                        }

                        // Display the watches that were loaded for this sheet.
                        Console.WriteLine($"Worksheet '{sheet.Name}' – Loaded {sheet.CellWatches.Count} watch(es):");
                        for (int i = 0; i < sheet.CellWatches.Count; i++)
                        {
                            CellWatch watch = sheet.CellWatches[i];
                            Console.WriteLine($"  Index {i}: Cell = {watch.CellName}, Row = {watch.Row}, Column = {watch.Column}");
                        }
                    }
                    catch (Exception sheetEx)
                    {
                        Console.WriteLine($"Error processing worksheet '{sheet.Name}': {sheetEx.Message}");
                    }
                }

                // Save the workbook with the restored watch window configuration.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with watch configuration to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
