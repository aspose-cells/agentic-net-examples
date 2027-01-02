using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace SvgHitTestingDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the demo.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Load a workbook (replace with your own file if needed)
                // -----------------------------------------------------------------
                string workbookPath = "sample.xlsx";
                if (!File.Exists(workbookPath))
                {
                    // Create a simple workbook on‑the‑fly if the file does not exist
                    CreateSampleWorkbook(workbookPath);
                    Console.WriteLine($"Created sample workbook at '{workbookPath}'.");
                }

                Workbook workbook = new Workbook(workbookPath);
                Worksheet sheet = workbook.Worksheets[0]; // we will work with the first sheet

                // -----------------------------------------------------------------
                // 2. Render the worksheet to SVG (in‑memory) and also save a copy
                // -----------------------------------------------------------------
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                    OnePagePerSheet = true
                };

                SheetRender renderer = new SheetRender(sheet, options);
                using (MemoryStream svgStream = new MemoryStream())
                {
                    // Render the first (and only) page of the sheet to SVG
                    renderer.ToImage(0, svgStream);
                    svgStream.Position = 0;

                    // Save the SVG to disk for visual verification
                    string svgPath = "sheet.svg";
                    File.WriteAllBytes(svgPath, svgStream.ToArray());
                    Console.WriteLine($"SVG representation saved to '{svgPath}'.");
                }

                // -----------------------------------------------------------------
                // 3. Perform hit‑testing: map a point (pixel coordinates) to a cell
                // -----------------------------------------------------------------
                Console.WriteLine("\nEnter hit‑test points (pixel coordinates) in the format X Y.");
                Console.WriteLine("Enter an empty line to finish.\n");

                while (true)
                {
                    Console.Write("Point> ");
                    string line = Console.ReadLine();
                    if (string.IsNullOrWhiteSpace(line))
                        break;

                    string[] parts = line.Trim().Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
                    if (parts.Length != 2 ||
                        !double.TryParse(parts[0], out double x) ||
                        !double.TryParse(parts[1], out double y))
                    {
                        Console.WriteLine("Invalid input. Please provide two numeric values separated by space.");
                        continue;
                    }

                    string cellAddress = HitTestCell(sheet, x, y);
                    if (cellAddress != null)
                    {
                        Console.WriteLine($"Point ({x}, {y}) lies inside cell {cellAddress}.");
                    }
                    else
                    {
                        Console.WriteLine($"Point ({x}, {y}) is outside the used range of the sheet.");
                    }
                }

                Console.WriteLine("\nDemo finished. Press any key to exit.");
                Console.ReadKey();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.ReadKey();
            }
        }

        /// <summary>
        /// Creates a tiny workbook with some data and formatting.
        /// </summary>
        private static void CreateSampleWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate a 5x5 grid with values
            for (int row = 0; row < 5; row++)
            {
                for (int col = 0; col < 5; col++)
                {
                    ws.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // Apply a simple style to make the SVG more interesting
            Style style = wb.CreateStyle();
            style.Font.Color = Color.Blue;
            style.Font.Size = 12;
            style.ForegroundColor = Color.LightYellow;
            style.Pattern = BackgroundType.Solid;
            ws.Cells.CreateRange(0, 0, 5, 5).ApplyStyle(style, new StyleFlag { Font = true, CellShading = true });

            wb.Save(path, SaveFormat.Xlsx);
        }

        /// <summary>
        /// Determines which cell (if any) contains the supplied point.
        /// The point coordinates are expected to be in the same pixel space
        /// that Aspose.Cells uses when rendering the sheet to an image.
        /// </summary>
        /// <param name="sheet">Worksheet to be examined.</param>
        /// <param name="x">X coordinate (pixel).</param>
        /// <param name="y">Y coordinate (pixel).</param>
        /// <returns>Cell address (e.g., "B3") or null if the point is outside the used range.</returns>
        private static string HitTestCell(Worksheet sheet, double x, double y)
        {
            try
            {
                int maxRow = sheet.Cells.MaxDataRow;
                int maxCol = sheet.Cells.MaxDataColumn;

                // Guard against empty sheets
                if (maxRow < 0 || maxCol < 0)
                    return null;

                // Approximate default pixel size for columns and rows.
                // These values work for typical default settings.
                const double defaultColumnPixelWidth = 64.0; // approximate width of a column in pixels
                const double defaultRowPixelHeight = 20.0;   // approximate height of a row in pixels

                int col = (int)(x / defaultColumnPixelWidth);
                int row = (int)(y / defaultRowPixelHeight);

                if (row >= 0 && row <= maxRow && col >= 0 && col <= maxCol)
                {
                    return CellsHelper.CellIndexToName(row, col);
                }

                return null;
            }
            catch
            {
                // In case of any unexpected error, treat as no hit.
                return null;
            }
        }
    }
}