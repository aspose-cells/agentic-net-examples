using System;
using System.IO;
using Aspose.Cells;

namespace LightCellsCopyDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for source and destination workbooks
                string sourcePath = "source.xlsx";
                string destPath = "dest.xls"; // LightCells works with XlsSaveOptions

                // Ensure a source workbook exists – create a simple one if missing
                if (!File.Exists(sourcePath))
                {
                    CreateSampleSourceWorkbook(sourcePath);
                    Console.WriteLine($"Sample source workbook created at '{sourcePath}'.");
                }

                // Load the source workbook (the only Workbook object we create)
                Workbook sourceWorkbook = new Workbook(sourcePath);
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0]; // copy the first sheet

                // Create the destination workbook – it will contain only the copied sheet
                Workbook destWorkbook = new Workbook();
                destWorkbook.Worksheets.Clear();               // remove the default sheet
                destWorkbook.Worksheets.Add("CopiedSheet");    // add an empty sheet for the copy

                // Configure LightCells save options with a custom data provider that copies cells
                XlsSaveOptions saveOptions = new XlsSaveOptions
                {
                    LightCellsDataProvider = new CopyLightCellsDataProvider(sourceSheet)
                };

                // Save the destination workbook using LightCells mode – no intermediate Workbook objects are created
                destWorkbook.Save(destPath, saveOptions);
                Console.WriteLine($"Data copied from '{sourcePath}' to '{destPath}' using LightCells API.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a simple source workbook with some data for demonstration purposes.
        /// </summary>
        private static void CreateSampleSourceWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Populate a few rows and columns with values, formulas and styles
            cells["A1"].PutValue("Item");
            cells["B1"].PutValue("Quantity");
            cells["C1"].PutValue("Price");
            cells["D1"].PutValue("Total");

            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(10);
            cells["C2"].PutValue(0.5);
            cells["D2"].Formula = "=B2*C2";

            cells["A3"].PutValue("Banana");
            cells["B3"].PutValue(5);
            cells["C3"].PutValue(0.3);
            cells["D3"].Formula = "=B3*C3";

            // Apply a simple style to header row
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = System.Drawing.Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            StyleFlag flag = new StyleFlag { Font = true, CellShading = true };
            cells.CreateRange("A1:D1").ApplyStyle(headerStyle, flag);

            wb.Save(path, SaveFormat.Xlsx);
        }
    }

    /// <summary>
    /// LightCells data provider that copies every cell from a source worksheet
    /// to the cell being saved in the destination workbook.
    /// </summary>
    public class CopyLightCellsDataProvider : LightCellsDataProvider
    {
        private readonly Worksheet _sourceSheet;

        public CopyLightCellsDataProvider(Worksheet sourceSheet)
        {
            _sourceSheet = sourceSheet ?? throw new ArgumentNullException(nameof(sourceSheet));
        }

        // Indicates that string values should be gathered (required for LightCells)
        public bool IsGatherString() => true;

        // Return 0 to let LightCells iterate over all rows and columns automatically
        public int NextRow() => 0;
        public int NextCell() => 0;

        // Called for each sheet being saved; we only have one sheet to copy
        public bool StartSheet(int sheetIndex) => sheetIndex == 0;

        // Called for each row; no special handling needed
        public void StartRow(Row row) { }

        // Called for each cell; copy value, formula and style from the source cell
        public void StartCell(Cell cell)
        {
            Cell srcCell = _sourceSheet.Cells[cell.Row, cell.Column];

            // Copy raw value (covers numbers, strings, dates, etc.)
            cell.PutValue(srcCell.Value);

            // Copy formula if present
            if (!string.IsNullOrEmpty(srcCell.Formula))
            {
                cell.Formula = srcCell.Formula;
            }

            // Copy style (font, color, borders, etc.)
            Style srcStyle = srcCell.GetStyle();
            cell.SetStyle(srcStyle);
        }
    }
}