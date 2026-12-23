// Title: Duplicate an Excel worksheet with all shapes while preserving Z‑order using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy worksheet and keep shape Z‑order | How to clone an Excel sheet with drawings preserving stacking order in .NET | AddCopy retain shape order when duplicating worksheet using Aspose.Cells | Programmatically duplicate a worksheet with shapes and maintain Z‑order in C# | Copy Excel worksheet with all objects preserving drawing order Aspose.Cells
// Tags: worksheet copy preserve shape Z-order Aspose.Cells | AddCopy method retain drawing order | duplicate Excel sheet with shapes .NET | clone worksheet maintain shape stacking | Aspose.Cells preserve shape order on sheet copy

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WorksheetCopyWithZOrder
{
    // The example loads a workbook, uses Workbook.Worksheets.AddCopy to duplicate a specified worksheet, automatically copies all shapes, and retains their original Z‑order. No extra code is required to preserve the drawing order, and the resulting workbook is saved to the target file.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the source workbook (e.g., "input.xlsx").
        /// args[1] - Name of the worksheet to copy (e.g., "Sheet1").
        /// args[2] - Path for the output workbook (e.g., "output.xlsx").
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: WorksheetCopyWithZOrder <inputFile> <sourceSheetName> <outputFile>");
                return;
            }

            string inputFile = args[0];
            string sourceSheetName = args[1];
            string outputFile = args[2];

            // Ensure the input file exists
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Input file \"{inputFile}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFile);
                Console.WriteLine($"Loaded workbook \"{inputFile}\".");

                // Locate the source worksheet
                Worksheet sourceWorksheet = workbook.Worksheets[sourceSheetName];
                if (sourceWorksheet == null)
                {
                    Console.WriteLine($"Worksheet \"{sourceSheetName}\" not found.");
                    return;
                }

                int sourceIndex = sourceWorksheet.Index;

                // Create a copy of the worksheet (shapes are copied automatically)
                int copiedIndex = workbook.Worksheets.AddCopy(sourceIndex);
                Worksheet copiedWorksheet = workbook.Worksheets[copiedIndex];
                Console.WriteLine($"Worksheet \"{sourceSheetName}\" copied to \"{copiedWorksheet.Name}\" (index {copiedIndex}).");

                // Preserve Z‑order of shapes (AddCopy already retains ordering; method kept for extensibility)
                PreserveShapeZOrder(sourceWorksheet, copiedWorksheet);

                // Save the result
                workbook.Save(outputFile);
                Console.WriteLine($"Workbook saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <param name="source">The original worksheet.</param>
        /// <param name="dest">The copied worksheet.</param>
        private static void PreserveShapeZOrder(Worksheet source, Worksheet dest)
        {
            // No action needed – shapes retain their Z‑order after AddCopy.
            // If custom ordering is required, it can be implemented here using Shape properties.
        }
    }
}
