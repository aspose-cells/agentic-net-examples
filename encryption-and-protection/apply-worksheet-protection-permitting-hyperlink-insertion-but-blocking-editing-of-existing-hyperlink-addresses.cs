using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine input and output file paths
                string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
                string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

                Workbook workbook;

                // Load existing workbook if the file exists; otherwise create a new one
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook(); // creates a default workbook with one worksheet
                }

                // Get the first worksheet
                Worksheet ws = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 1. Unlock all cells (by default cells are locked, so we need to make them editable)
                // -----------------------------------------------------------------
                Style unlockedStyle = workbook.CreateStyle();
                unlockedStyle.IsLocked = false; // unlock cells

                StyleFlag unlockFlag = new StyleFlag
                {
                    Locked = true // apply the Locked attribute
                };

                ws.Cells.ApplyStyle(unlockedStyle, unlockFlag);

                // -----------------------------------------------------------------
                // 2. Lock cells that already contain hyperlinks
                // -----------------------------------------------------------------
                foreach (Hyperlink link in ws.Hyperlinks)
                {
                    // Hyperlink may span a range; lock each cell in that range using its Area property
                    CellArea area = link.Area;
                    for (int row = area.StartRow; row <= area.EndRow; row++)
                    {
                        for (int col = area.StartColumn; col <= area.EndColumn; col++)
                        {
                            Cell cell = ws.Cells[row, col];
                            Style style = cell.GetStyle();
                            style.IsLocked = true; // lock this cell
                            cell.SetStyle(style);
                        }
                    }
                }

                // -----------------------------------------------------------------
                // 3. Protect the worksheet
                //    - Existing hyperlink cells are locked, preventing address changes
                // -----------------------------------------------------------------
                ws.Protect(ProtectionType.All);
                // Note: AllowInsertHyperlink is not available in this version of Aspose.Cells.
                // If needed, adjust protection options accordingly.

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}