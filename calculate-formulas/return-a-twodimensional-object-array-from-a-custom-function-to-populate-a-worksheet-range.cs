using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        // Retrieve a two‑dimensional object array from the custom function
        object[,] data = GetSampleData();

        // Populate the worksheet range starting at A1 with the array
        sheet.Cells["A1"].PutValue(data);

        // Save the workbook
        workbook.Save("Output.xlsx");
    }

    // Custom function that returns a two‑dimensional object array
    static object[,] GetSampleData()
    {
        // Example 3x3 data set
        object[,] result = new object[3, 3];

        result[0, 0] = "Name";
        result[0, 1] = "Age";
        result[0, 2] = "City";

        result[1, 0] = "Alice";
        result[1, 1] = 30;
        result[1, 2] = "New York";

        result[2, 0] = "Bob";
        result[2, 1] = 25;
        result[2, 2] = "London";

        return result;
    }
}