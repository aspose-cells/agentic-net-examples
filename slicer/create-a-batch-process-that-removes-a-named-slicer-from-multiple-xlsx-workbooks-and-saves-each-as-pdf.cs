// Title: Batch remove a specific slicer from multiple XLSX workbooks and save each as PDF with Aspose.Cells for .NET
// Common Searches: C# code to delete a named slicer from all Excel files in a folder using Aspose.Cells | How to automate removal of slicers and convert workbooks to PDF in .NET | Aspose.Cells batch processing to strip slicers before PDF export | Remove slicer by name from each worksheet and generate PDF with C# | Command‑line tool for bulk slicer cleanup and PDF conversion of XLSX files
// Tags: Aspose.Cells remove slicer batch processing | C# delete slicer by name | XLSX to PDF conversion after slicer removal | automate slicer cleanup in Excel workbooks | command line Aspose.Cells slicer removal

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers;
using Aspose.Cells.Pivot;
using Aspose.Cells.Rendering;

namespace RemoveSlicerBatch
{
    // A console application that takes an input folder, a slicer name, and an output folder, iterates over every .xlsx file, removes the specified slicer from all worksheets using Aspose.Cells' SlicerCollection, and saves the modified workbook as a PDF. The tool logs progress, handles missing slicers, and creates the output directory if needed.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: RemoveSlicerBatch <inputFolder> <slicerName> <outputFolder>");
                return;
            }

            string inputFolder = args[0];
            string slicerName = args[1];
            string outputFolder = args[2];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder \"{inputFolder}\" does not exist.");
                return;
            }

            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error: Could not create output folder \"{outputFolder}\". {ex.Message}");
                    return;
                }
            }

            // Get all .xlsx files in the input folder (non‑recursive)
            string[] xlsxFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (xlsxFiles.Length == 0)
            {
                Console.WriteLine($"No XLSX files found in \"{inputFolder}\".");
                return;
            }

            Console.WriteLine($"Found {xlsxFiles.Length} workbook(s). Starting processing...");

            foreach (string xlsxPath in xlsxFiles)
            {
                try
                {
                    // Load the workbook
                    using (Workbook workbook = new Workbook(xlsxPath))
                    {
                        bool slicerRemoved = false;

                        // Iterate through all worksheets to locate the slicer
                        foreach (Worksheet sheet in workbook.Worksheets)
                        {
                            // The Slicers property returns a SlicerCollection
                            SlicerCollection slicers = sheet.Slicers;

                            // Search for a slicer with the specified name
                            for (int i = slicers.Count - 1; i >= 0; i--) // iterate backwards because we may remove items
                            {
                                Slicer slicer = slicers[i];
                                // Most recent Aspose.Cells versions expose the Name property
                                // If not available, you can compare other identifiable properties (e.g., Caption)
                                if (string.Equals(slicer.Name, slicerName, StringComparison.Ordinal))
                                {
                                    // Remove the slicer from the collection
                                    slicers.RemoveAt(i);
                                    slicerRemoved = true;
                                    Console.WriteLine($"Removed slicer \"{slicerName}\" from worksheet \"{sheet.Name}\" in \"{Path.GetFileName(xlsxPath)}\".");
                                    // If the slicer appears only once per workbook, you can break here
                                    // break;
                                }
                            }
                        }

                        if (!slicerRemoved)
                        {
                            Console.WriteLine($"Warning: Slicer \"{slicerName}\" not found in \"{Path.GetFileName(xlsxPath)}\".");
                        }

                        // Prepare PDF output path
                        string pdfFileName = Path.GetFileNameWithoutExtension(xlsxPath) + ".pdf";
                        string pdfPath = Path.Combine(outputFolder, pdfFileName);

                        // Save as PDF using default options
                        workbook.Save(pdfPath, SaveFormat.Pdf);
                        Console.WriteLine($"Saved PDF: {pdfPath}");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing \"{Path.GetFileName(xlsxPath)}\": {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }
    }
}
