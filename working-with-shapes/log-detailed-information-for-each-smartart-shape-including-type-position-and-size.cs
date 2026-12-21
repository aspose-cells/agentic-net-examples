// Title: How to log SmartArt shape type, position, size, and inner elements from an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# enumerate SmartArt shapes and get their coordinates | Retrieve SmartArt dimensions and alternative text in a .xlsx file with Aspose.Cells | Convert SmartArt to GroupShape and list inner shapes using Aspose.Cells .NET | Log SmartArt shape properties to a text file in a C# console application | Extract position and size of SmartArt objects from Excel worksheets with Aspose.Cells
// Tags: SmartArt shape property extraction Aspose.Cells | log SmartArt coordinates C# | convert SmartArt to GroupShape Aspose.Cells | enumerate inner shapes of SmartArt .NET | retrieve SmartArt alternative text Aspose.Cells | Excel SmartArt metadata logging C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SmartArtLogger
{
    // The example loads an Excel workbook with Aspose.Cells, scans each worksheet for SmartArt shapes, and writes detailed information to a text file. For every SmartArt shape it records the shape type, left/top coordinates, width, height, and any alternative text. It also attempts to convert the SmartArt to a GroupShape via GetResultOfSmartArt, logging the count and properties (type, position, size) of each inner shape. Console output provides progress and error handling, making it easy to audit SmartArt metadata programmatically.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path
            string workbookPath;
            if (args.Length > 0)
            {
                workbookPath = args[0];
            }
            else
            {
                // Default path – adjust as needed
                workbookPath = "InputSmartArt.xlsx";
            }

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            // Prepare log file
            string logFilePath = "SmartArtLog.txt";
            try
            {
                if (File.Exists(logFilePath))
                {
                    File.Delete(logFilePath);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Warning: Could not delete existing log file. {ex.Message}");
            }

            using (StreamWriter logWriter = new StreamWriter(logFilePath, false))
            {
                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Workbook '{workbookPath}' loaded successfully.");
                    logWriter.WriteLine($"Workbook '{workbookPath}' loaded successfully.");
                    logWriter.WriteLine();

                    // Iterate through all worksheets
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        Console.WriteLine($"Processing worksheet: {sheet.Name}");
                        logWriter.WriteLine($"Worksheet: {sheet.Name}");

                        ShapeCollection shapes = sheet.Shapes;
                        bool anySmartArt = false;

                        // Iterate through all shapes in the worksheet
                        for (int i = 0; i < shapes.Count; i++)
                        {
                            Shape shape = shapes[i];

                            // Check if the shape is a SmartArt object
                            if (shape.IsSmartArt)
                            {
                                anySmartArt = true;
                                SmartArtShape smartArt = shape as SmartArtShape;
                                if (smartArt == null)
                                {
                                    // Fallback – should not happen because IsSmartArt is true
                                    Console.WriteLine($"  Shape at index {i} reports IsSmartArt but cannot be cast.");
                                    logWriter.WriteLine($"  Shape at index {i} reports IsSmartArt but cannot be cast.");
                                    continue;
                                }

                                // Log basic SmartArt information
                                Console.WriteLine($"  SmartArt Shape #{i}");
                                logWriter.WriteLine($"  SmartArt Shape #{i}");

                                // Shape type (inherited from Shape.Type)
                                Console.WriteLine($"    Type               : {smartArt.Type}");
                                logWriter.WriteLine($"    Type               : {smartArt.Type}");

                                // Position and size (in pixels)
                                Console.WriteLine($"    Left (pixels)      : {smartArt.Left}");
                                Console.WriteLine($"    Top (pixels)       : {smartArt.Top}");
                                Console.WriteLine($"    Width (pixels)     : {smartArt.Width}");
                                Console.WriteLine($"    Height (pixels)    : {smartArt.Height}");
                                logWriter.WriteLine($"    Left (pixels)      : {smartArt.Left}");
                                logWriter.WriteLine($"    Top (pixels)       : {smartArt.Top}");
                                logWriter.WriteLine($"    Width (pixels)     : {smartArt.Width}");
                                logWriter.WriteLine($"    Height (pixels)    : {smartArt.Height}");

                                // Alternative text (if any)
                                if (!string.IsNullOrEmpty(smartArt.AlternativeText))
                                {
                                    Console.WriteLine($"    Alternative Text   : {smartArt.AlternativeText}");
                                    logWriter.WriteLine($"    Alternative Text   : {smartArt.AlternativeText}");
                                }

                                // Attempt to convert SmartArt to a GroupShape to expose inner elements
                                try
                                {
                                    GroupShape groupResult = smartArt.GetResultOfSmartArt();
                                    if (groupResult != null)
                                    {
                                        Console.WriteLine($"    Converted to GroupShape with {groupResult.GetGroupedShapes().Length} inner shapes.");
                                        logWriter.WriteLine($"    Converted to GroupShape with {groupResult.GetGroupedShapes().Length} inner shapes.");

                                        Shape[] innerShapes = groupResult.GetGroupedShapes();
                                        for (int j = 0; j < innerShapes.Length; j++)
                                        {
                                            Shape inner = innerShapes[j];
                                            Console.WriteLine($"      Inner Shape #{j}");
                                            Console.WriteLine($"        Type   : {inner.Type}");
                                            Console.WriteLine($"        Left   : {inner.Left}");
                                            Console.WriteLine($"        Top    : {inner.Top}");
                                            Console.WriteLine($"        Width  : {inner.Width}");
                                            Console.WriteLine($"        Height : {inner.Height}");
                                            logWriter.WriteLine($"      Inner Shape #{j}");
                                            logWriter.WriteLine($"        Type   : {inner.Type}");
                                            logWriter.WriteLine($"        Left   : {inner.Left}");
                                            logWriter.WriteLine($"        Top    : {inner.Top}");
                                            logWriter.WriteLine($"        Width  : {inner.Width}");
                                            logWriter.WriteLine($"        Height : {inner.Height}");
                                        }
                                    }
                                    else
                                    {
                                        Console.WriteLine("    GetResultOfSmartArt returned null – no group representation available.");
                                        logWriter.WriteLine("    GetResultOfSmartArt returned null – no group representation available.");
                                    }
                                }
                                catch (Exception exConv)
                                {
                                    Console.WriteLine($"    Error converting SmartArt to GroupShape: {exConv.Message}");
                                    logWriter.WriteLine($"    Error converting SmartArt to GroupShape: {exConv.Message}");
                                }

                                Console.WriteLine(); // Blank line for readability
                                logWriter.WriteLine();
                            }
                        }

                        if (!anySmartArt)
                        {
                            Console.WriteLine("  No SmartArt shapes found in this worksheet.");
                            logWriter.WriteLine("  No SmartArt shapes found in this worksheet.");
                        }

                        Console.WriteLine(); // Separate worksheets
                        logWriter.WriteLine();
                    }

                    Console.WriteLine($"Logging completed. Details saved to '{logFilePath}'.");
                    logWriter.WriteLine($"Logging completed. Details saved to '{logFilePath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Unexpected error: {ex.Message}");
                    logWriter.WriteLine($"Unexpected error: {ex.Message}");
                }
            }
        }
    }
}
