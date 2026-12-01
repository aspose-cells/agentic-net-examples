// Title: Extract cells from a defined print area using Aspose.Cells LightCellsDataProvider in C#
// Common Searches: Aspose.Cells LightCellsDataProvider extract cells within print area C# | C# read Excel print area and retrieve cell values with Aspose.Cells | Parse Excel print area string to CellArea using Aspose.Cells .NET | Create new workbook from extracted print area cells using LightCells in C# | Capture only print‑area cells when saving a workbook with LightCells in C#
// Tags: lightcells print area extraction c# | aspose.cells parse print area string | extract cells from defined print area | save extracted print area workbook c# | excel lightcells data provider usage

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace LightCellsPrintAreaExtractor
{
    // Simple container for extracted cell information
    // The sample loads an Excel workbook (or creates one), ensures a print area is set on the first worksheet, converts the print area string (e.g., "A2:B4") into a CellArea structure, and uses a custom LightCellsDataProvider implementation to collect every cell whose row and column fall inside that area. After LightCells processing, the extracted cell addresses and values are displayed, and an optional new workbook containing only those cells is saved as "ExtractedPrintArea.xlsx".
    public class CellInfo
    {
        public int Row { get; set; }                     // Zero‑based row index
        public int Column { get; set; }                  // Zero‑based column index
        public object? Value { get; set; }               // Cell value (nullable)
    }

    // LightCellsDataProvider implementation that captures cells inside a given print area
    public class PrintAreaExtractor : LightCellsDataProvider
    {
        private readonly CellArea _printArea;
        public List<CellInfo> Extracted { get; } = new List<CellInfo>();

        public PrintAreaExtractor(CellArea printArea)
        {
            _printArea = printArea;
        }

        // Gather all string values
        public bool IsGatherString() => true;

        // Process every row (return 0 to start from the first row)
        public int NextRow() => 0;

        // Process every cell in the current row (return 0 to start from the first column)
        public int NextCell() => 0;

        public void StartRow(Row row) { /* No custom handling needed */ }

        public bool StartSheet(int sheetIndex) => true;

        // Capture cells that fall inside the defined print area
        public void StartCell(Cell cell)
        {
            if (cell.Row >= _printArea.StartRow && cell.Row <= _printArea.EndRow &&
                cell.Column >= _printArea.StartColumn && cell.Column <= _printArea.EndColumn)
            {
                Extracted.Add(new CellInfo
                {
                    Row = cell.Row,
                    Column = cell.Column,
                    Value = cell.Value
                });
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Load the workbook (or create a sample one if not present)
                // ------------------------------------------------------------
                string inputPath = "input.xlsx";
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a sample workbook...");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];

                    // Populate sample data (A1:C6)
                    ws.Cells["A1"].PutValue("Header1");
                    ws.Cells["B1"].PutValue("Header2");
                    ws.Cells["C1"].PutValue("Header3");
                    for (int r = 2; r <= 6; r++)
                    {
                        ws.Cells[r - 1, 0].PutValue($"R{r - 1}C1");
                        ws.Cells[r - 1, 1].PutValue(r * 10);
                        ws.Cells[r - 1, 2].PutValue(DateTime.Today.AddDays(r));
                    }

                    // Define a print area (A2:B4) – this is the region we will extract
                    ws.PageSetup.PrintArea = "A2:B4";

                    // Save the sample workbook for reference (optional)
                    workbook.Save("sample_input.xlsx", SaveFormat.Xlsx);
                    Console.WriteLine("Sample workbook saved as \"sample_input.xlsx\".");
                }

                // ------------------------------------------------------------
                // 2. Ensure a print area is defined on the first worksheet
                // ------------------------------------------------------------
                Worksheet worksheet = workbook.Worksheets[0];
                if (string.IsNullOrEmpty(worksheet.PageSetup.PrintArea))
                {
                    worksheet.PageSetup.PrintArea = "A1:C5";
                    Console.WriteLine("No print area defined. Setting default print area to \"A1:C5\".");
                }

                // ------------------------------------------------------------
                // 3. Convert the print area string to a CellArea structure
                // ------------------------------------------------------------
                CellArea printArea = ParsePrintArea(worksheet.PageSetup.PrintArea);
                Console.WriteLine($"Print area resolved to rows {printArea.StartRow}-{printArea.EndRow}, columns {printArea.StartColumn}-{printArea.EndColumn}.");

                // ------------------------------------------------------------
                // 4. Create the LightCellsDataProvider that will capture cells
                // ------------------------------------------------------------
                var extractor = new PrintAreaExtractor(printArea);

                // Configure LightCells save options
                var saveOptions = new XlsSaveOptions
                {
                    LightCellsDataProvider = extractor
                };

                // ------------------------------------------------------------
                // 5. Trigger LightCells processing by saving to a memory stream
                // ------------------------------------------------------------
                using (var ms = new MemoryStream())
                {
                    workbook.Save(ms, saveOptions);
                }

                // ------------------------------------------------------------
                // 6. Output the extracted cells
                // ------------------------------------------------------------
                Console.WriteLine("\nExtracted cells within the print area:");
                foreach (var ci in extractor.Extracted)
                {
                    string address = CellsHelper.CellIndexToName(ci.Row, ci.Column);
                    Console.WriteLine($"{address}: {ci.Value}");
                }

                // ------------------------------------------------------------
                // 7. (Optional) Create a new workbook containing only the extracted cells
                // ------------------------------------------------------------
                if (extractor.Extracted.Count > 0)
                {
                    var extractedWb = new Workbook();
                    var extractedWs = extractedWb.Worksheets[0];

                    foreach (var ci in extractor.Extracted)
                    {
                        extractedWs.Cells[ci.Row, ci.Column].PutValue(ci.Value);
                    }

                    string outputPath = "ExtractedPrintArea.xlsx";
                    extractedWb.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"\nA new workbook with the extracted area has been saved to \"{outputPath}\".");
                }
                else
                {
                    Console.WriteLine("\nNo cells were found inside the defined print area.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        // Helper to parse a print area string like "A2:B4" into a CellArea struct
        private static CellArea ParsePrintArea(string areaStr)
        {
            var parts = areaStr.Split(':');
            if (parts.Length != 2)
                throw new ArgumentException("Invalid print area format.");

            CellNameToRowColumn(parts[0], out int startRow, out int startColumn);
            CellNameToRowColumn(parts[1], out int endRow, out int endColumn);

            return new CellArea
            {
                StartRow = startRow,
                StartColumn = startColumn,
                EndRow = endRow,
                EndColumn = endColumn
            };
        }

        // Custom parser because CellsHelper.CellNameToRowColumn is not available in newer versions
        private static void CellNameToRowColumn(string cellName, out int row, out int column)
        {
            if (string.IsNullOrWhiteSpace(cellName))
                throw new ArgumentException("Cell name cannot be null or empty.");

            int i = 0;
            column = 0;
            // Parse column letters
            while (i < cellName.Length && char.IsLetter(cellName[i]))
            {
                column = column * 26 + (char.ToUpper(cellName[i]) - 'A' + 1);
                i++;
            }
            // Parse row numbers
            if (i >= cellName.Length)
                throw new ArgumentException($"Invalid cell name \"{cellName}\".");

            string rowPart = cellName.Substring(i);
            if (!int.TryParse(rowPart, out int rowNumber))
                throw new ArgumentException($"Invalid row number in cell name \"{cellName}\".");

            row = rowNumber - 1;      // Zero‑based
            column = column - 1;      // Zero‑based
        }
    }
}
