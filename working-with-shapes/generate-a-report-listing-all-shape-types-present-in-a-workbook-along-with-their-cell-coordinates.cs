using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeReportGenerator
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expects a single argument: the path to the Excel workbook.
        /// If no argument is supplied, the program will attempt to open "input.xlsx" in the current directory.
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            try
            {
                // Determine the workbook file to load.
                string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook \"{workbookPath}\" loaded successfully.");
                Console.WriteLine();

                // Prepare a list to hold report lines.
                List<string> reportLines = new List<string>();
                reportLines.Add("Worksheet,Shape Index,Shape Type,Top‑Left Cell,Bottom‑Right Cell");

                // Iterate through each worksheet.
                for (int wsIndex = 0; wsIndex < workbook.Worksheets.Count; wsIndex++)
                {
                    Worksheet sheet = workbook.Worksheets[wsIndex];
                    ShapeCollection shapes = sheet.Shapes;

                    // Iterate through each shape in the worksheet.
                    for (int shapeIndex = 0; shapeIndex < shapes.Count; shapeIndex++)
                    {
                        try
                        {
                            Shape shape = shapes[shapeIndex];

                            // Determine a human‑readable shape type.
                            string shapeType = GetShapeTypeDescription(shape);

                            // Retrieve cell coordinates (top‑left and bottom‑right).
                            string topLeft = $"R{shape.UpperLeftRow + 1}C{shape.UpperLeftColumn + 1}";
                            string bottomRight = $"R{shape.LowerRightRow + 1}C{shape.LowerRightColumn + 1}";

                            // Build the CSV line.
                            string line = $"{sheet.Name},{shapeIndex},{shapeType},{topLeft},{bottomRight}";
                            reportLines.Add(line);
                        }
                        catch (Exception exShape)
                        {
                            Console.WriteLine($"Warning: Failed to process shape at index {shapeIndex} on sheet \"{sheet.Name}\".");
                            Console.WriteLine(exShape.ToString());
                        }
                    }
                }

                // Output the report to console.
                Console.WriteLine("Shape Report:");
                foreach (string line in reportLines)
                {
                    Console.WriteLine(line);
                }

                // Optionally, write the report to a file.
                string reportPath = "ShapeReport.csv";
                File.WriteAllLines(reportPath, reportLines);
                Console.WriteLine();
                Console.WriteLine($"Report written to \"{reportPath}\".");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output full exception details.
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }

        /// <summary>
        /// Returns a descriptive string for the given shape.
        /// </summary>
        /// <param name="shape">The shape instance.</param>
        /// <returns>A string describing the shape type.</returns>
        private static string GetShapeTypeDescription(Shape shape)
        {
            // Specific derived types have more meaningful names.
            if (shape is TextBox)
                return "TextBox";
            if (shape is OleObject)
                return "OleObject";

            // For AutoShape types, use the AutoShapeType enum.
            // AutoShapeType.Unknown indicates the shape is not an AutoShape.
            if (shape.AutoShapeType != AutoShapeType.Unknown)
                return $"AutoShape ({shape.AutoShapeType})";

            // Fallback to the .NET type name.
            return shape.GetType().Name;
        }
    }
}