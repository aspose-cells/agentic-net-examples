using System;
using System.IO;
using Aspose.Cells;

namespace CopyRangeWithFormulas
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the source and destination workbooks
            string sourcePath = "source.xlsx";
            string destinationPath = "destination.xlsx";

            // Validate source file existence
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Source file not found: {sourcePath}");
                return;
            }

            try
            {
                // Load the source workbook
                Workbook sourceWb = new Workbook(sourcePath);
                sourceWb.FileName = sourcePath; // needed for external reference resolution

                // Choose the worksheet and range to copy
                Worksheet sourceWs = sourceWb.Worksheets[0];
                CellArea sourceArea = CellArea.CreateCellArea("A1", "C10");

                // Create a new destination workbook (empty)
                Workbook destWb = new Workbook();
                destWb.FileName = destinationPath; // used for external link updates

                // Ensure there is at least one worksheet in the destination workbook
                Worksheet destWs = destWb.Worksheets[0];
                destWs.Name = "CopiedData";

                // Copy the range cell‑by‑cell (preserves formulas)
                try
                {
                    for (int r = sourceArea.StartRow; r <= sourceArea.EndRow; r++)
                    {
                        for (int c = sourceArea.StartColumn; c <= sourceArea.EndColumn; c++)
                        {
                            Cell srcCell = sourceWs.Cells[r, c];
                            int destRow = r - sourceArea.StartRow;
                            int destCol = c - sourceArea.StartColumn;
                            Cell destCell = destWs.Cells[destRow, destCol];

                            if (srcCell.IsFormula)
                            {
                                destCell.Formula = srcCell.Formula;
                            }
                            else
                            {
                                destCell.PutValue(srcCell.Value);
                            }
                        }
                    }
                }
                catch (Exception copyEx)
                {
                    Console.WriteLine("Error while copying cells:");
                    Console.WriteLine(copyEx.Message);
                    return;
                }

                // Update external references inside formulas to point to the new file name.
                UpdateExternalReferences(destWs, Path.GetFileName(sourcePath), Path.GetFileName(destinationPath));

                // Save the destination workbook
                destWb.Save(destinationPath, SaveFormat.Xlsx);

                Console.WriteLine($"Range copied successfully from '{sourcePath}' to '{destinationPath}'.");
                Console.WriteLine("External references inside formulas have been updated to the new file name.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the copy operation:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Scans all cells in the given worksheet, finds formulas that contain external references
        /// to the old file name, and replaces them with the new file name.
        /// </summary>
        /// <param name="worksheet">Worksheet to process.</param>
        /// <param name="oldFileName">Original source workbook file name (e.g., source.xlsx).</param>
        /// <param name="newFileName">Destination workbook file name (e.g., destination.xlsx).</param>
        private static void UpdateExternalReferences(Worksheet worksheet, string oldFileName, string newFileName)
        {
            // External references are typically in the form: ='[source.xlsx]Sheet1'!A1
            string oldReferencePattern = $"[{oldFileName}]";
            string newReferencePattern = $"[{newFileName}]";

            Cells cells = worksheet.Cells;
            int maxRow = cells.MaxDataRow;
            int maxCol = cells.MaxDataColumn;

            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = cells[row, col];
                    if (cell != null && cell.IsFormula)
                    {
                        string formula = cell.Formula;
                        if (!string.IsNullOrEmpty(formula) && formula.Contains(oldReferencePattern))
                        {
                            cell.Formula = formula.Replace(oldReferencePattern, newReferencePattern);
                        }
                    }
                }
            }
        }
    }
}