using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace SvgIconInserter
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the folder containing SVG files.
            // You can change this path or pass it as a command‑line argument.
            string svgFolderPath = args.Length > 0 ? args[0] : @"C:\SvgIcons";

            // Validate folder existence.
            if (!Directory.Exists(svgFolderPath))
            {
                Console.WriteLine($"Error: The folder \"{svgFolderPath}\" does not exist.");
                return;
            }

            // Get all SVG files in the folder (non‑recursive).
            string[] svgFiles = Directory.GetFiles(svgFolderPath, "*.svg", SearchOption.TopDirectoryOnly);
            if (svgFiles.Length == 0)
            {
                Console.WriteLine($"No SVG files found in \"{svgFolderPath}\".");
                return;
            }

            // Create a new workbook and get the first worksheet.
            using (Workbook workbook = new Workbook())
            {
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Icons";

                // Starting row index (zero‑based). Row ten = index 9.
                int currentRow = 9;
                int columnIndex = 0; // Column A

                foreach (string svgPath in svgFiles.OrderBy(p => p))
                {
                    try
                    {
                        // Open the SVG file as a stream.
                        using (FileStream svgStream = new FileStream(svgPath, FileMode.Open, FileAccess.Read))
                        {
                            // Add the SVG picture to the worksheet.
                            // Aspose.Cells automatically handles SVG when the stream is provided.
                            sheet.Pictures.Add(currentRow, columnIndex, svgStream);
                        }

                        // Optionally, write the file name next to the icon for reference.
                        sheet.Cells[currentRow, columnIndex + 1].PutValue(Path.GetFileName(svgPath));

                        Console.WriteLine($"Inserted \"{Path.GetFileName(svgPath)}\" at row {currentRow + 1}.");
                        currentRow++; // Move to the next row for the next icon.
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to insert \"{Path.GetFileName(svgPath)}\": {ex.Message}");
                    }
                }

                // Auto‑fit rows so that each SVG is fully visible.
                sheet.AutoFitRows(currentRow - 1, currentRow - 1);

                // Save the workbook.
                string outputPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "SvgIconsWorkbook.xlsx");
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save workbook: {ex.Message}");
                }
            }
        }
    }
}