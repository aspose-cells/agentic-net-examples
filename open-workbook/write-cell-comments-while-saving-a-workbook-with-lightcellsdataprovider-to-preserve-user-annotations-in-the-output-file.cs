using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace LightCellsCommentsDemo
{
    // Custom LightCellsDataProvider that iterates through all sheets, rows and cells.
    // It does not modify cell values, ensuring that existing comments are preserved.
    public class PreserveCommentsLightCellsDataProvider : LightCellsDataProvider
    {
        // Return true if string values should be gathered (required for normal saving).
        public bool IsGatherString()
        {
            return true;
        }

        // Return -1 to let the engine decide the next cell (process all cells).
        public int NextCell()
        {
            return -1;
        }

        // Return -1 to let the engine decide the next row (process all rows).
        public int NextRow()
        {
            return -1;
        }

        // Called when a cell is about to be processed. No changes are made here.
        public void StartCell(Cell cell)
        {
            // Intentionally left blank – we only need to preserve existing data/comments.
        }

        // Called when a row is about to be processed. No special handling required.
        public void StartRow(Row row)
        {
        }

        // Called when a sheet is about to be processed.
        // Return true to process the sheet; false would skip it.
        public bool StartSheet(int sheetIndex)
        {
            return true;
        }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate some sample data.
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.20);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(0.80);

                // 3. Add comments to a few cells.
                int commentIdxA2 = sheet.Comments.Add("A2");
                sheet.Comments[commentIdxA2].Note = "Fresh apples from the orchard.";
                int commentIdxB2 = sheet.Comments.Add("B2");
                sheet.Comments[commentIdxB2].Note = "Discounted price for today.";
                int commentIdxA3 = sheet.Comments.Add("A3");
                sheet.Comments[commentIdxA3].Note = "Ripe bananas.";

                // 4. Prepare XlsbSaveOptions with the custom LightCellsDataProvider.
                XlsbSaveOptions saveOptions = new XlsbSaveOptions
                {
                    LightCellsDataProvider = new PreserveCommentsLightCellsDataProvider()
                };

                // 5. Save the workbook to a memory stream using LightCells mode.
                using (MemoryStream ms = new MemoryStream())
                {
                    workbook.Save(ms, saveOptions);

                    // Reset stream position for reading.
                    ms.Seek(0, SeekOrigin.Begin);

                    // 6. Load the saved workbook to verify that comments are still present.
                    Workbook loadedWorkbook = new Workbook(ms);
                    Worksheet loadedSheet = loadedWorkbook.Worksheets[0];

                    Console.WriteLine("Comments after saving with LightCellsDataProvider:");
                    foreach (Comment comment in loadedSheet.Comments)
                    {
                        // Build cell address from row/column.
                        string cellAddress = CellsHelper.CellIndexToName(comment.Row, comment.Column);
                        Console.WriteLine($"Cell {cellAddress}: {comment.Note}");
                    }

                    // Optional: Save to a physical file for manual inspection.
                    string outputPath = "WorkbookWithComments.xlsx";
                    try
                    {
                        // Ensure the directory exists (handle null when only a file name is provided).
                        string directory = Path.GetDirectoryName(outputPath);
                        if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                        {
                            Directory.CreateDirectory(directory);
                        }

                        loadedWorkbook.Save(outputPath);
                        Console.WriteLine($"Workbook saved to '{outputPath}'.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine("Failed to save workbook to file:");
                        Console.WriteLine(ex.Message);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}