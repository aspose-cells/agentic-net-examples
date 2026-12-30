using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCustomFunctionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the Excel workbook that will host the custom function call.
                // If the file does not exist, a new workbook will be created.
                string workbookPath = "CustomFunctionDemo.xlsx";

                // Path to the add‑in file (XLA or XLAM) that contains the custom function implementation.
                // Adjust the path as needed for your environment.
                string addInFilePath = Path.Combine("AddIns", "MyCustomFunctions.xlam");

                // Name of the custom function as defined inside the add‑in.
                string functionName = "MyAdd";

                // Verify that the add‑in file exists.
                if (!File.Exists(addInFilePath))
                {
                    Console.WriteLine($"Add‑in file not found: {addInFilePath}");
                    Console.WriteLine("Please place the .xlam file at the specified location and retry.");
                    return;
                }

                // Load or create the workbook.
                Workbook workbook;
                if (File.Exists(workbookPath))
                {
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded existing workbook: {workbookPath}");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook.");
                }

                // Register the custom function with the workbook.
                // The third parameter (lib) indicates whether the path is relative to the Add‑In library.
                // Here we set it to false because the path is relative to the workbook location.
                int functionId = workbook.Worksheets.RegisterAddInFunction(addInFilePath, functionName, false);
                Console.WriteLine($"Registered add‑in function '{functionName}' with ID {functionId}.");

                // Optionally register a second function from the same add‑in using the ID obtained above.
                string secondFunctionName = "MyMultiply";
                workbook.Worksheets.RegisterAddInFunction(functionId, secondFunctionName);
                Console.WriteLine($"Registered second function '{secondFunctionName}' using the same add‑in ID.");

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Put some sample data that the custom functions will use.
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["B1"].PutValue(3);
                cells["B2"].PutValue(4);

                // Assign a formula that calls the custom function with required parameters.
                cells["C1"].Formula = $"={functionName}(A1, B1)";
                Console.WriteLine($"Set formula in C1: {cells["C1"].Formula}");

                // Assign a formula that calls the second custom function.
                cells["C2"].Formula = $"={secondFunctionName}(A2, B2)";
                Console.WriteLine($"Set formula in C2: {cells["C2"].Formula}");

                // Calculate all formulas in the workbook.
                try
                {
                    workbook.CalculateFormula();
                    Console.WriteLine("Formula calculation completed.");
                }
                catch (Exception calcEx)
                {
                    Console.WriteLine($"Error during formula calculation: {calcEx.Message}");
                }

                // Output the results of the custom function calls.
                Console.WriteLine($"Result of {functionName}(A1, B1) in C1: {cells["C1"].Value}");
                Console.WriteLine($"Result of {secondFunctionName}(A2, B2) in C2: {cells["C2"].Value}");

                // Save the workbook.
                try
                {
                    workbook.Save(workbookPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to: {workbookPath}");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Error saving workbook: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}