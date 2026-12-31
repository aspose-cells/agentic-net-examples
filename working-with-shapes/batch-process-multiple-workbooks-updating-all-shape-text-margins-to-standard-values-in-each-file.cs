using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

class Program
{
    /// <summary>
    /// Batch processes all workbook files in a folder, setting a standard set of text margins
    /// for every shape that contains text.
    /// 
    /// Standard margin values (points):
    ///   Top    = 36.0
    ///   Bottom = 36.0
    ///   Left   = 18.0
    ///   Right  = 18.0
    /// </summary>
    /// <param name="args">
    /// args[0] - path to the input folder containing workbooks (default: "InputWorkbooks")
    /// args[1] - path to the output folder where modified workbooks will be saved (default: "OutputWorkbooks")
    /// </param>
    static void Main(string[] args)
    {
        // Resolve input and output directories
        string inputFolder = args.Length > 0 ? args[0] : "InputWorkbooks";
        string outputFolder = args.Length > 1 ? args[1] : "OutputWorkbooks";

        if (!Directory.Exists(inputFolder))
        {
            Console.WriteLine($"[ERROR] Input folder does not exist: {inputFolder}");
            return;
        }

        // Ensure the output folder exists
        Directory.CreateDirectory(outputFolder);

        // Gather all supported workbook files (xlsx, xls, csv, etc.)
        string[] workbookFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
        if (workbookFiles.Length == 0)
        {
            Console.WriteLine($"[INFO] No files found in \"{inputFolder}\".");
            return;
        }

        foreach (string filePath in workbookFiles)
        {
            try
            {
                Console.WriteLine($"[INFO] Loading workbook: {Path.GetFileName(filePath)}");
                Workbook workbook = new Workbook(filePath);

                // Iterate through every worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through every shape on the worksheet
                    foreach (Shape shape in sheet.Shapes)
                    {
                        // Only shapes that have a TextBody (most shapes that can contain text)
                        if (shape.TextBody != null)
                        {
                            ShapeTextAlignment alignment = shape.TextBody.TextAlignment;

                            // Apply the standard margins
                            alignment.TopMarginPt = 36.0;
                            alignment.BottomMarginPt = 36.0;
                            alignment.LeftMarginPt = 18.0;
                            alignment.RightMarginPt = 18.0;

                            // Disable automatic margin calculation to enforce the values
                            alignment.IsAutoMargin = false;
                        }
                    }
                }

                // Save the modified workbook to the output folder, preserving the original file name
                string outputPath = Path.Combine(outputFolder, Path.GetFileName(filePath));
                workbook.Save(outputPath);
                Console.WriteLine($"[SUCCESS] Saved updated workbook to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[ERROR] Failed to process \"{Path.GetFileName(filePath)}\": {ex.Message}");
            }
        }

        Console.WriteLine("[INFO] Batch processing completed.");
    }
}