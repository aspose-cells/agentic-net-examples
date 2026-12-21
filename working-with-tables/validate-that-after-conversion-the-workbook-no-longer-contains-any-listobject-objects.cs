using Aspose.Cells;
using System;

class Program
{
    static void Main()
    {
        // Load the workbook that resulted from the conversion process
        // (replace "converted.xlsx" with the actual path to the converted file)
        Workbook workbook = new Workbook("converted.xlsx");

        // Flag to indicate presence of any ListObject in the workbook
        bool containsListObjects = false;

        // Iterate through all worksheets and check ListObjects collection
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            if (sheet.ListObjects.Count > 0)
            {
                containsListObjects = true;
                break; // No need to continue once a ListObject is found
            }
        }

        // Output validation result
        if (containsListObjects)
        {
            Console.WriteLine("Validation failed: Workbook still contains ListObject objects.");
        }
        else
        {
            Console.WriteLine("Validation passed: Workbook does not contain any ListObject objects.");
        }
    }
}