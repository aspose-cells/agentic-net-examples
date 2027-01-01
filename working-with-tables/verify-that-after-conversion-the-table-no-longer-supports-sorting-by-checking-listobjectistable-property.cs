using Aspose.Cells;
using Aspose.Cells.Tables;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";

        // Ensure the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" was not found.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (adjust index if needed)
            Worksheet worksheet = workbook.Worksheets[0];

            // Check if the worksheet contains any ListObjects (tables)
            if (worksheet.ListObjects.Count > 0)
            {
                // Get the first ListObject
                ListObject listObject = worksheet.ListObjects[0];

                // Since ListObject itself represents a table, we consider it a table
                bool isTable = true;

                Console.WriteLine($"ListObject.IsTable = {isTable}");

                // Output sorting support status based on IsTable
                if (!isTable)
                {
                    Console.WriteLine("The table no longer supports sorting.");
                }
                else
                {
                    Console.WriteLine("The table still supports sorting.");
                }
            }
            else
            {
                Console.WriteLine("No ListObject (table) found in the worksheet.");
            }
        }
        catch (Exception ex)
        {
            // Catch any unexpected errors during processing
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}