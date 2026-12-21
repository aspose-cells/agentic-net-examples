// Title: Import a two‑dimensional double array into a worksheet starting at row 5, column 2 with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# import double[,] array starting at row 5 column 2 | How to use ImportTwoDimensionArray with an offset in a .NET workbook | Convert double[,] to object[,] for Aspose.Cells data import | Insert a 2D numeric array into an Excel worksheet at a specific cell using Aspose.Cells | Overwrite existing cells when importing an array with Aspose.Cells C#
// Tags: ImportTwoDimensionArray start cell offset | double[,] to object[,] conversion for Aspose.Cells | C# import two‑dimensional numeric array into Excel | worksheet data import with row and column offset | save workbook as Xlsx after data import

using System;
using Aspose.Cells;

// The example creates a double[,] array, converts it to an object[,] array, opens a new Workbook, accesses the first worksheet, and calls Worksheet.Cells.ImportTwoDimensionArray to place the data beginning at row 5, column 2 (zero‑based indices 4 and 1). The workbook is then saved as ArrayImport.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Define a two‑dimensional double array to import
            double[,] data = new double[,]
            {
                { 1.1, 2.2, 3.3 },
                { 4.4, 5.5, 6.6 },
                { 7.7, 8.8, 9.9 }
            };

            // Convert the double[,] array to object[,] because ImportTwoDimensionArray expects object[,]
            int rows = data.GetLength(0);
            int cols = data.GetLength(1);
            object[,] objData = new object[rows, cols];
            for (int i = 0; i < rows; i++)
                for (int j = 0; j < cols; j++)
                    objData[i, j] = data[i, j];

            // Create a new workbook (default format is XLSX)
            Workbook workbook = new Workbook();

            // Access the first worksheet (index 0)
            Worksheet worksheet = workbook.Worksheets[0];

            // Import the array starting at row 5 (zero‑based index 4) and column 2 (zero‑based index 1)
            // The last argument 'false' means the data will overwrite existing cells rather than inserting rows/columns
            worksheet.Cells.ImportTwoDimensionArray(objData, 4, 1, false);

            // Save the workbook to a file
            string outputFile = "ArrayImport.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Successfully imported array and saved workbook to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
