using System;
using Aspose.Cells;

namespace CustomFunctionRangeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and obtain the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Simulate a custom function that returns a 2x2 array.
                //    For this demo we directly assign the array to the cell.
                // -----------------------------------------------------------------
                object[,] resultArray = new object[2, 2];
                resultArray[0, 0] = 10;
                resultArray[0, 1] = 20;
                resultArray[1, 0] = 30;
                resultArray[1, 1] = 40;

                Cell targetCell = worksheet.Cells["A1"];
                targetCell.PutValue(resultArray); // Store the array in the cell.

                // -----------------------------------------------------------------
                // 3. Retrieve the evaluated value from the cell.
                //    The cell's Value property holds the two‑dimensional array.
                // -----------------------------------------------------------------
                object evaluatedValue = targetCell.Value;

                // -----------------------------------------------------------------
                // 4. Display the returned range of values.
                // -----------------------------------------------------------------
                if (evaluatedValue is object[,] array)
                {
                    Console.WriteLine("Returned range:");
                    int rows = array.GetLength(0);
                    int cols = array.GetLength(1);
                    for (int r = 0; r < rows; r++)
                    {
                        for (int c = 0; c < cols; c++)
                        {
                            Console.Write($"{array[r, c]}\t");
                        }
                        Console.WriteLine();
                    }
                }
                else
                {
                    Console.WriteLine($"Returned scalar value: {evaluatedValue}");
                }

                // -----------------------------------------------------------------
                // 5. (Optional) Save the workbook to verify the result in Excel.
                // -----------------------------------------------------------------
                string outputPath = "CustomFunctionResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}