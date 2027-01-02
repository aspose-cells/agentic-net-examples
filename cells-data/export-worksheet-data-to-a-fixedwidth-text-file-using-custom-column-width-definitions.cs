using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace FixedWidthExportDemo
{
    class Program
    {
        /// <summary>
        /// Exports worksheet data to a fixed‑width text file using custom column width definitions.
        /// </summary>
        static void Main(string[] args)
        {
            // Define input and output file paths.
            // If command‑line arguments are supplied, they override the defaults.
            string inputPath = args.Length > 0 ? args[0] : "SampleData.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "ExportedFixedWidth.txt";

            try
            {
                // -----------------------------------------------------------------
                // 1. Load or create a workbook.
                // -----------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook in memory.");
                    workbook = CreateSampleWorkbook();
                }

                // -----------------------------------------------------------------
                // 2. Define column widths (in characters) for fixed‑width export.
                // -----------------------------------------------------------------
                double[] columnWidths = new double[] { 12, 20, 15, 25 };

                // -----------------------------------------------------------------
                // 3. Ensure the output directory exists.
                // -----------------------------------------------------------------
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // -----------------------------------------------------------------
                // 4. Export the first worksheet to a fixed‑width text file.
                // -----------------------------------------------------------------
                Console.WriteLine($"Saving fixed‑width text file to \"{outputPath}\"...");
                ExportWorksheetToFixedWidth(workbook.Worksheets[0], outputPath, columnWidths);
                Console.WriteLine("Export completed successfully.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Writes the contents of a worksheet to a fixed‑width text file.
        /// </summary>
        /// <param name="worksheet">The worksheet to export.</param>
        /// <param name="outputPath">The file path to write.</param>
        /// <param name="colWidths">Array of column widths (in characters).</param>
        private static void ExportWorksheetToFixedWidth(Worksheet worksheet, string outputPath, double[] colWidths)
        {
            try
            {
                using (StreamWriter writer = new StreamWriter(outputPath, false, Encoding.UTF8))
                {
                    Cells cells = worksheet.Cells;
                    int maxRow = cells.MaxDataRow;
                    int maxCol = Math.Min(cells.MaxDataColumn, colWidths.Length - 1);

                    for (int row = 0; row <= maxRow; row++)
                    {
                        StringBuilder lineBuilder = new StringBuilder();

                        for (int col = 0; col <= maxCol; col++)
                        {
                            string cellText = cells[row, col]?.StringValue ?? string.Empty;
                            int width = (int)colWidths[col];

                            // Truncate if longer than the defined width.
                            if (cellText.Length > width)
                                cellText = cellText.Substring(0, width);

                            // Pad right to achieve fixed width.
                            lineBuilder.Append(cellText.PadRight(width));
                        }

                        writer.WriteLine(lineBuilder.ToString());
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to write fixed‑width file: {ex.Message}");
                throw;
            }
        }

        /// <summary>
        /// Creates a simple workbook with sample data for demonstration purposes.
        /// </summary>
        /// <returns>A Workbook instance populated with sample data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Header row
            cells["A1"].PutValue("ID");
            cells["B1"].PutValue("Product Name");
            cells["C1"].PutValue("Category");
            cells["D1"].PutValue("Description");

            // Sample rows
            cells["A2"].PutValue(101);
            cells["B2"].PutValue("Wireless Mouse");
            cells["C2"].PutValue("Electronics");
            cells["D2"].PutValue("Ergonomic wireless mouse with USB receiver.");

            cells["A3"].PutValue(102);
            cells["B3"].PutValue("Coffee Mug");
            cells["C3"].PutValue("Kitchenware");
            cells["D3"].PutValue("Ceramic mug, 350ml capacity, microwave safe.");

            cells["A4"].PutValue(103);
            cells["B4"].PutValue("Notebook");
            cells["C4"].PutValue("Stationery");
            cells["D4"].PutValue("A5 size ruled notebook, 200 pages.");

            // Auto‑fit rows for better visual inspection (optional, does not affect export)
            ws.AutoFitRow(0, ws.Cells.MaxDataRow, 0, ws.Cells.MaxDataColumn);

            return wb;
        }
    }
}