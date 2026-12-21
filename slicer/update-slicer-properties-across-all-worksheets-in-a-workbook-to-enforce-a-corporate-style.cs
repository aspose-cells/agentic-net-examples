// Title: Apply a corporate slicer style to every worksheet in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# update slicer style for all worksheets in a workbook | set slicer width height and number of columns across multiple sheets with Aspose.Cells | prepend custom text to slicer captions programmatically using Aspose.Cells .NET | bulk modify slicer properties in an Excel file via Aspose.Cells API | apply SlicerStyleDark2 to every slicer in an Excel workbook using C#
// Tags: apply corporate slicer style Aspose.Cells | set slicer width and height programmatically | configure slicer number of columns .NET | prepend text to slicer caption using Aspose | iterate all worksheets to update slicers

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers;

namespace UpdateSlicerCorporateStyle
{
    // The C# console app validates input paths, loads an Excel workbook with Aspose.Cells, defines corporate slicer settings (style, column count, width, height), iterates through each worksheet, updates every slicer's StyleType, NumberOfColumns, Width, Height, and adds a "Corporate - " prefix to captions when missing, then saves the modified workbook to a new file while handling errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Error: No input file path provided.");
                Console.WriteLine("Usage: UpdateSlicerCorporateStyle.exe <inputFilePath> [outputFilePath]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            string outputPath;
            if (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
            {
                outputPath = args[1];
            }
            else
            {
                string directory = Path.GetDirectoryName(inputPath);
                string fileName = Path.GetFileNameWithoutExtension(inputPath);
                string extension = Path.GetExtension(inputPath);
                outputPath = Path.Combine(directory, $"Updated_{fileName}{extension}");
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Define corporate style settings
                const SlicerStyleType corporateStyle = SlicerStyleType.SlicerStyleDark2; // Example corporate style
                const int corporateColumns = 2;               // Number of columns in slicer
                const double corporateWidth = 200;            // Width in points
                const double corporateHeight = 100;           // Height in points

                bool anySlicerUpdated = false;

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Access the slicer collection for the current worksheet
                    SlicerCollection slicers = sheet.Slicers;

                    // If there are no slicers on this sheet, continue to next sheet
                    if (slicers == null || slicers.Count == 0)
                    {
                        continue;
                    }

                    // Update each slicer
                    for (int i = 0; i < slicers.Count; i++)
                    {
                        Slicer slicer = slicers[i];

                        // Apply corporate style settings
                        slicer.StyleType = corporateStyle;
                        slicer.NumberOfColumns = corporateColumns;
                        slicer.Width = corporateWidth;
                        slicer.Height = corporateHeight;

                        // Optionally, you could enforce a standard caption format
                        // Example: prepend "Corporate - " if not already present
                        if (!slicer.Caption.StartsWith("Corporate - ", StringComparison.OrdinalIgnoreCase))
                        {
                            slicer.Caption = $"Corporate - {slicer.Caption}";
                        }

                        anySlicerUpdated = true;
                        Console.WriteLine($"Updated slicer \"{slicer.Name}\" on worksheet \"{sheet.Name}\".");
                    }
                }

                if (!anySlicerUpdated)
                {
                    Console.WriteLine("No slicers were found in the workbook. No changes were made.");
                }

                // Save the updated workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Capture any unexpected errors and display them
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
