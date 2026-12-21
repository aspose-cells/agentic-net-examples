// Title: Programmatically list all cells that use the Light1 theme background in an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells code to find cells with Light1 (Background1) theme color in an .xlsx file | How to enumerate Excel cells that have the Light1 theme background using Aspose.Cells | Aspose.Cells .NET example for auditing cells with Background1 theme color | List cell addresses with Light1 theme background in Excel via C# | Generate a report of cells using Light1 theme in an Excel workbook with Aspose.Cells
// Tags: Aspose.Cells enumerate cells with Light1 theme background | C# audit Excel workbook for Background1 theme color | detect specific theme color in Excel cells using Aspose.Cells | generate report of cells using Light1 theme in .xlsx | Excel theme color inspection with Aspose.Cells for .NET

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace Light1ThemeAuditor
{
    // The example loads a workbook with Aspose.Cells, iterates through each worksheet and every existing cell, checks each cell's style for a BackgroundThemeColor of type Background1 (the Light1 theme), records matching cell addresses, prints them to the console, and optionally writes the audit list to a text file.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: Light1ThemeAuditor <input.xlsx> [output.txt]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : null;

            // Verify that the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // List to hold audit results
                List<string> auditLines = new List<string>();
                auditLines.Add($"Audit of workbook: {inputPath}");
                auditLines.Add($"Generated on: {DateTime.Now}");
                auditLines.Add(string.Empty);

                // Iterate through each worksheet
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    // Iterate through each cell that actually exists (has data or style)
                    foreach (Cell cell in worksheet.Cells)
                    {
                        // Retrieve the cell's style
                        Style style = cell.GetStyle();

                        // Get the background theme color (null if not a theme color)
                        ThemeColor bgTheme = style.BackgroundThemeColor;

                        // Check if the background theme color is Background1 (corresponds to Light1)
                        if (bgTheme != null && bgTheme.ColorType == ThemeColorType.Background1)
                        {
                            // Record worksheet name and cell address (e.g., Sheet1!A5)
                            string line = $"{worksheet.Name}!{cell.Name}";
                            auditLines.Add(line);
                        }
                    }
                }

                // Output results
                if (auditLines.Count == 3) // only header lines, no matches found
                {
                    Console.WriteLine("No cells with Light1 theme background were found.");
                    auditLines.Add("No cells with Light1 theme background were found.");
                }
                else
                {
                    Console.WriteLine("Cells using Light1 theme background:");
                    for (int i = 3; i < auditLines.Count; i++) // skip header lines
                    {
                        Console.WriteLine(auditLines[i]);
                    }
                }

                // If an output file was requested, write the audit to that file
                if (!string.IsNullOrEmpty(outputPath))
                {
                    File.WriteAllLines(outputPath, auditLines);
                    Console.WriteLine($"Audit written to: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
