// Title: How to fill an Excel worksheet matrix using Aspose.Cells Range with a two‑dimensional int array in C#
// Common Searches: Aspose.Cells C# fill a worksheet range with a 2D int[,] array | Create a matrix layout in Excel using Aspose.Cells Range object | Write multidimensional array to Excel cells and save as XLSX with Aspose.Cells | C# example for assigning a two‑dimensional array to a worksheet range in Aspose.Cells | How to use Worksheet.Cells.CreateRange to insert a matrix in Aspose.Cells
// Tags: fill range from 2d array Aspose.Cells | create matrix layout worksheet Aspose.Cells C# | assign int[,] to worksheet cells Aspose.Cells | save workbook as xlsx Aspose.Cells | worksheet cells create range with dimensions Aspose.Cells

using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace RangeMatrixTemplate
{
    // The example creates a new Workbook, defines a 4x5 int[,] matrix, uses Worksheet.Cells.CreateRange to build a range matching the matrix size starting at A1, assigns the matrix to the range's Value property, prints the written values to the console, and saves the file as "MatrixFromArray.xlsx" while handling any exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Define a two‑dimensional source array (matrix)
                int[,] sourceMatrix = new int[,]
                {
                    { 11, 12, 13, 14, 15 },
                    { 21, 22, 23, 24, 25 },
                    { 31, 32, 33, 34, 35 },
                    { 41, 42, 43, 44, 45 }
                };

                // Determine the size of the matrix
                int rows = sourceMatrix.GetLength(0);
                int cols = sourceMatrix.GetLength(1);

                // Create a range that matches the matrix dimensions (starting at A1)
                AsposeRange matrixRange = worksheet.Cells.CreateRange(0, 0, rows, cols);

                // Fill the range with the source matrix
                matrixRange.Value = sourceMatrix;

                // Verify that the data was written correctly by reading back
                Console.WriteLine("Matrix written to worksheet:");
                for (int r = 0; r < rows; r++)
                {
                    for (int c = 0; c < cols; c++)
                    {
                        Console.Write(worksheet.Cells[r, c].StringValue.PadRight(5));
                    }
                    Console.WriteLine();
                }

                // Save the workbook to a file
                string outputPath = "MatrixFromArray.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred while creating the matrix layout:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
