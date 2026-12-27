// Title: Batch add a signature line shape to all Excel workbooks in a directory with Aspose.Cells for .NET
// Common Searches: C# how to insert a rectangle shape as a signature line into multiple Excel files using Aspose.Cells | automate adding a signature placeholder to every .xlsx file in a folder with Aspose.Cells .NET | batch process Excel workbooks to add a signature line shape at the bottom of the first sheet in C# | Aspose.Cells add visual signature line to all workbooks in a directory programmatically | loop through Excel files and add a shape with text 'Signature Line' using Aspose.Cells in .NET
// Tags: batch insert shape Aspose.Cells | signature line placeholder Excel | process multiple workbooks C# | save updated workbooks Aspose | add visual signature shape .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace BatchSignatureAdder
{
    // The C# program scans a specified input folder for Excel files (.xls, .xlsx, .xlsm, .xlsb), loads each workbook with Aspose.Cells, adds a centered rectangle shape labeled "Signature Line" near the bottom of the first worksheet, and saves the modified workbook to an output folder while handling non‑Excel files and load/save errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output directories.
            string inputDir = args.Length > 0 ? args[0] : "Input";
            string outputDir = args.Length > 1 ? args[1] : "Output";

            if (!Directory.Exists(inputDir))
            {
                Console.WriteLine($"Input directory does not exist: {inputDir}");
                return;
            }

            // Ensure the output directory exists.
            Directory.CreateDirectory(outputDir);

            // Supported Excel extensions.
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb" };

            string[] files = Directory.GetFiles(inputDir);
            int processedCount = 0;

            foreach (string filePath in files)
            {
                try
                {
                    if (!File.Exists(filePath))
                    {
                        Console.WriteLine($"File not found (skipped): {filePath}");
                        continue;
                    }

                    string ext = Path.GetExtension(filePath).ToLowerInvariant();
                    if (Array.IndexOf(extensions, ext) < 0)
                    {
                        Console.WriteLine($"Skipping non‑Excel file: {Path.GetFileName(filePath)}");
                        continue;
                    }

                    Console.WriteLine($"Processing: {Path.GetFileName(filePath)}");

                    // Load the workbook safely.
                    Workbook workbook;
                    try
                    {
                        workbook = new Workbook(filePath);
                    }
                    catch (Exception loadEx)
                    {
                        Console.WriteLine($"Failed to load workbook '{Path.GetFileName(filePath)}': {loadEx.Message}");
                        continue;
                    }

                    // Add a visual signature placeholder to the first worksheet.
                    Worksheet sheet = workbook.Worksheets[0];

                    // Determine placement near the bottom of the sheet.
                    int upperLeftRow = sheet.Cells.MaxDataRow + 2; // two rows below last data
                    int upperLeftColumn = 0;
                    int height = 100; // points
                    int width = 300;  // points

                    try
                    {
                        // Add a rectangle shape that will act as a signature line placeholder.
                        Shape shape = sheet.Shapes.AddShape(
                            MsoDrawingType.Rectangle,
                            upperLeftRow,
                            upperLeftColumn,
                            0,
                            0,
                            height,
                            width);

                        // Configure the shape to look like a signature line.
                        shape.Text = "Signature Line";
                        shape.TextHorizontalAlignment = TextAlignmentType.Center;
                        shape.Line.Weight = 1.0;
                        shape.Line.DashStyle = MsoLineDashStyle.Solid;
                    }
                    catch (Exception shapeEx)
                    {
                        Console.WriteLine($"Failed to add signature placeholder: {shapeEx.Message}");
                    }

                    // Determine output file path.
                    string outputPath = Path.Combine(outputDir, Path.GetFileName(filePath));

                    // Save the workbook; format is inferred from the file extension.
                    try
                    {
                        workbook.Save(outputPath);
                        Console.WriteLine($"Saved signed workbook to: {outputPath}");
                        processedCount++;
                    }
                    catch (Exception saveEx)
                    {
                        Console.WriteLine($"Failed to save workbook '{Path.GetFileName(filePath)}': {saveEx.Message}");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing file '{Path.GetFileName(filePath)}': {ex.Message}");
                }
            }

            Console.WriteLine($"Batch processing completed. {processedCount} file(s) processed.");
        }
    }
}
