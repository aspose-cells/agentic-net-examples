using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeOnlySheetFlagger
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expects a single argument: the path to the Excel workbook to analyze.
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            Console.WriteLine("=== Shape‑Only Worksheet Detector ===");

            if (args == null || args.Length != 1)
            {
                Console.WriteLine("Usage: ShapeOnlySheetFlagger <path-to-workbook>");
                return;
            }

            string workbookPath = args[0];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found – \"{workbookPath}\"");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);
                WorksheetCollection sheets = workbook.Worksheets;

                bool anyFlagged = false;

                for (int i = 0; i < sheets.Count; i++)
                {
                    Worksheet sheet = sheets[i];
                    string sheetName = sheet.Name;

                    // Access shapes in the worksheet.
                    ShapeCollection shapes = sheet.Shapes;
                    int shapeCount = shapes?.Count ?? 0;

                    // Access cells to determine data range.
                    Cells cells = sheet.Cells;
                    int maxDataRow = cells.MaxDataRow;       // -1 if no data cells
                    int maxDataColumn = cells.MaxDataColumn; // -1 if no data cells

                    // Flag condition: shapes exist but no data cells.
                    if (shapeCount > 0 && maxDataRow == -1 && maxDataColumn == -1)
                    {
                        anyFlagged = true;
                        Console.WriteLine($"[FLAGGED] Worksheet \"{sheetName}\" (Index {i}) contains {shapeCount} shape(s) but no data cells.");
                    }
                }

                if (!anyFlagged)
                {
                    Console.WriteLine("No shape‑only worksheets were detected.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred while processing the workbook: {ex.Message}");
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}