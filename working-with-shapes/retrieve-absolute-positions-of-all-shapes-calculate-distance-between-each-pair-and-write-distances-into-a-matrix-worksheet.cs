using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeDistanceMatrix
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expected arguments:
        ///   0 - path to the input Excel file that contains shapes.
        ///   1 - (optional) path to the output Excel file. If omitted, the input file will be overwritten.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ShapeDistanceMatrix <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : inputPath;

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Use the first worksheet that contains shapes.
                Worksheet sourceSheet = workbook.Worksheets[0];
                ShapeCollection shapes = sourceSheet.Shapes;

                if (shapes == null || shapes.Count == 0)
                {
                    Console.WriteLine("No shapes were found in the first worksheet.");
                    return;
                }

                // Collect absolute positions (TopToCorner, LeftToCorner) for each shape.
                List<(int Top, int Left)> positions = new List<(int, int)>();
                for (int i = 0; i < shapes.Count; i++)
                {
                    Shape shape = shapes[i];
                    int left = shape.LeftToCorner;
                    int top = shape.TopToCorner;
                    positions.Add((top, left));
                    Console.WriteLine($"Shape {i}: Top={top}px, Left={left}px");
                }

                int count = positions.Count;
                double[,] distanceMatrix = new double[count, count];

                // Compute Euclidean distances between each pair of shapes.
                for (int i = 0; i < count; i++)
                {
                    distanceMatrix[i, i] = 0.0;
                    for (int j = i + 1; j < count; j++)
                    {
                        int dx = positions[i].Left - positions[j].Left;
                        int dy = positions[i].Top - positions[j].Top;
                        double distance = Math.Sqrt(dx * dx + dy * dy);
                        distanceMatrix[i, j] = distance;
                        distanceMatrix[j, i] = distance; // symmetric
                    }
                }

                // Create (or replace) a worksheet to hold the matrix.
                const string matrixSheetName = "ShapeDistances";
                Worksheet matrixSheet = workbook.Worksheets[matrixSheetName];
                if (matrixSheet != null)
                {
                    // Clear existing content if the sheet already exists.
                    matrixSheet.Cells.Clear();
                }
                else
                {
                    int newIndex = workbook.Worksheets.Add();
                    matrixSheet = workbook.Worksheets[newIndex];
                    matrixSheet.Name = matrixSheetName;
                }

                // Write header row and column (shape indices starting from 1)
                Cells cells = matrixSheet.Cells;
                for (int i = 0; i < count; i++)
                {
                    cells[i + 1, 0].PutValue($"S{i + 1}");
                    cells[0, i + 1].PutValue($"S{i + 1}");
                }

                // Fill the distance values
                for (int i = 0; i < count; i++)
                {
                    for (int j = 0; j < count; j++)
                    {
                        cells[i + 1, j + 1].PutValue(distanceMatrix[i, j]);
                    }
                }

                // Auto‑fit columns for better readability
                matrixSheet.AutoFitColumns();

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Distance matrix written to worksheet \"{matrixSheetName}\" and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}