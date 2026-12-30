using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WorksheetContentClassifier
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// Expects a single argument: the full path to the Excel workbook to analyze.
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            Console.WriteLine("=== Aspose.Cells Worksheet Content Classifier ===");

            if (args == null || args.Length != 1)
            {
                Console.WriteLine("Usage: WorksheetContentClassifier <full_path_to_excel_file>");
                return;
            }

            string workbookPath = args[0];

            if (!System.IO.File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found at '{workbookPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook: {workbookPath}");
                Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");

                // Iterate through each worksheet
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    string sheetName = sheet.Name;

                    // ----- Cell data detection -----
                    // MaxDataRow and MaxDataColumn return -1 when no data exists.
                    int maxDataRow = sheet.Cells.MaxDataRow;
                    int maxDataColumn = sheet.Cells.MaxDataColumn;
                    bool hasCellData = maxDataRow >= 0 && maxDataColumn >= 0;

                    // ----- Shape detection -----
                    // ShapeCollection inherits from CollectionBase<T> and provides Count.
                    ShapeCollection shapes = sheet.Shapes;
                    bool hasShapes = shapes != null && shapes.Count > 0;

                    // ----- Classification -----
                    string classification;
                    if (hasCellData && !hasShapes)
                    {
                        classification = "Data‑Only";
                    }
                    else if (!hasCellData && hasShapes)
                    {
                        classification = "Shape‑Only";
                    }
                    else if (hasCellData && hasShapes)
                    {
                        classification = "Mixed Content";
                    }
                    else
                    {
                        classification = "Empty (no data, no shapes)";
                    }

                    // Output results for the current worksheet
                    Console.WriteLine($"Worksheet [{i}] \"{sheetName}\":");
                    Console.WriteLine($"  Cell data present : {hasCellData}");
                    if (hasCellData)
                    {
                        Console.WriteLine($"    MaxDataRow    : {maxDataRow}");
                        Console.WriteLine($"    MaxDataColumn : {maxDataColumn}");
                    }
                    Console.WriteLine($"  Shapes present    : {hasShapes}");
                    if (hasShapes)
                    {
                        Console.WriteLine($"    Shape count   : {shapes.Count}");
                    }
                    Console.WriteLine($"  Classification   : {classification}");
                    Console.WriteLine(new string('-', 50));
                }

                Console.WriteLine("Classification completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}