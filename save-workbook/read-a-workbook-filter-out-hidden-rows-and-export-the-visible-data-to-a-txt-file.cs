using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsVisibleRowsExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths – adjust as needed.
            string inputFile = "input.xlsx";
            string outputFile = "visible_data.txt";

            // Validate input file existence.
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Load the source workbook.
                Workbook sourceWb = new Workbook(inputFile);

                // Create a new workbook that will contain only visible rows.
                Workbook visibleWb = new Workbook();
                // Remove the default empty sheet that comes with a new workbook.
                visibleWb.Worksheets.Clear();

                // Process each worksheet in the source workbook.
                foreach (Worksheet srcSheet in sourceWb.Worksheets)
                {
                    // Create a corresponding sheet in the destination workbook.
                    Worksheet destSheet = visibleWb.Worksheets.Add(srcSheet.Name);
                    int destRow = 0;

                    // Determine the last row and column that contain data.
                    int maxDataRow = srcSheet.Cells.MaxDataRow;
                    int maxDataColumn = srcSheet.Cells.MaxDataColumn;

                    // Iterate through each row.
                    for (int srcRow = 0; srcRow <= maxDataRow; srcRow++)
                    {
                        // Check if the row is hidden.
                        bool isHidden = srcSheet.Cells.Rows[srcRow].IsHidden;

                        if (isHidden)
                            continue; // Skip hidden rows.

                        // Copy each cell in the visible row.
                        for (int col = 0; col <= maxDataColumn; col++)
                        {
                            Cell srcCell = srcSheet.Cells[srcRow, col];
                            if (srcCell.Type != CellValueType.IsNull)
                            {
                                Cell destCell = destSheet.Cells[destRow, col];
                                destCell.PutValue(srcCell.Value);
                            }
                        }

                        destRow++;
                    }

                    // If the sheet ended up empty (no visible rows), remove it.
                    if (destRow == 0)
                    {
                        int index = visibleWb.Worksheets.IndexOf(destSheet);
                        if (index >= 0)
                            visibleWb.Worksheets.RemoveAt(index);
                    }
                }

                // If no visible rows were found in any sheet, create an empty file.
                if (visibleWb.Worksheets.Count == 0)
                {
                    File.WriteAllText(outputFile, string.Empty);
                    Console.WriteLine("No visible rows found. An empty TXT file has been created.");
                }
                else
                {
                    // Configure TXT save options.
                    TxtSaveOptions saveOptions = new TxtSaveOptions
                    {
                        // Use tab as the delimiter; change if another separator is required.
                        Separator = '\t',
                        // Export only the active sheet (the one we built).
                        ExportAllSheets = false,
                        // Trim leading/trailing blank rows/columns for a cleaner file.
                        TrimLeadingBlankRowAndColumn = true,
                        TrimTailingBlankCells = true
                    };

                    // Save the workbook containing only visible rows to a TXT file.
                    visibleWb.Save(outputFile, saveOptions);
                    Console.WriteLine($"Visible data exported successfully to \"{outputFile}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}