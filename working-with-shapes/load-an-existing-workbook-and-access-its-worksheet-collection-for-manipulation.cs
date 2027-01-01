using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsLoadAndManipulate
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file names (relative to the executable directory)
            string inputFile = "input.xlsx";
            string outputFile = "output.xlsx";

            try
            {
                // Ensure the input workbook exists; if not, create a simple one for demonstration
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Input file \"{inputFile}\" not found. Creating a sample workbook.");

                    // Create a new workbook with a default worksheet
                    Workbook sampleWorkbook = new Workbook();

                    // Access the default worksheet (index 0)
                    Worksheet sampleSheet = sampleWorkbook.Worksheets[0];
                    sampleSheet.Name = "SampleSheet";

                    // Populate a few cells with sample data
                    sampleSheet.Cells["A1"].PutValue("ID");
                    sampleSheet.Cells["B1"].PutValue("Name");
                    sampleSheet.Cells["A2"].PutValue(1);
                    sampleSheet.Cells["B2"].PutValue("Alice");
                    sampleSheet.Cells["A3"].PutValue(2);
                    sampleSheet.Cells["B3"].PutValue("Bob");

                    // Save the sample workbook as the expected input file
                    sampleWorkbook.Save(inputFile, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved as \"{inputFile}\".");
                }

                // Load the existing workbook from the file system
                Workbook workbook = new Workbook(inputFile);
                Console.WriteLine($"Workbook \"{inputFile}\" loaded successfully.");

                // Access the Worksheet collection
                WorksheetCollection worksheets = workbook.Worksheets;
                Console.WriteLine($"Number of worksheets in the workbook: {worksheets.Count}");

                // Iterate through existing worksheets and display their names
                for (int i = 0; i < worksheets.Count; i++)
                {
                    Console.WriteLine($"Worksheet {i}: \"{worksheets[i].Name}\"");
                }

                // Add a new worksheet to the workbook
                int newSheetIndex = worksheets.Add();
                Worksheet newWorksheet = worksheets[newSheetIndex];
                newWorksheet.Name = "NewSheet";
                Console.WriteLine($"Added new worksheet at index {newSheetIndex} with name \"{newWorksheet.Name}\".");

                // Manipulate cells in the newly added worksheet
                newWorksheet.Cells["A1"].PutValue("Product");
                newWorksheet.Cells["B1"].PutValue("Price");
                newWorksheet.Cells["A2"].PutValue("Laptop");
                newWorksheet.Cells["B2"].PutValue(999.99);
                newWorksheet.Cells["A3"].PutValue("Smartphone");
                newWorksheet.Cells["B3"].PutValue(599.49);

                // Demonstrate reading a cell value from the first existing worksheet
                Worksheet firstWorksheet = worksheets[0];
                Cell firstCell = firstWorksheet.Cells["A1"];
                Console.WriteLine($"First worksheet \"{firstWorksheet.Name}\" cell A1 contains: {firstCell.Value?.ToString() ?? "null"}");

                // Save the modified workbook to a new file
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Modified workbook saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors without suppressing them
                Console.WriteLine("An error occurred during workbook processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}