using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCustomFunctionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the custom add‑in file (XLA/XLAM) that contains the user‑defined function.
            // The file must exist on disk; otherwise the registration will fail.
            string addInPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "MyAddIn.xlam");

            if (!File.Exists(addInPath))
            {
                Console.WriteLine($"Add‑in file not found: {addInPath}");
                Console.WriteLine("Please place a valid XLA/XLAM file that defines the function 'MyCustomFunc' in the application folder.");
                return;
            }

            try
            {
                // 1. Create a new workbook and obtain the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Register the custom function contained in the add‑in file.
                //    The third argument (false) indicates that the path is relative to the workbook,
                //    not to the Aspose.Cells Add‑In library folder.
                int functionId = workbook.Worksheets.RegisterAddInFunction(addInPath, "MyCustomFunc", false);
                Console.WriteLine($"Custom function registered with ID: {functionId}");

                // (Optional) Register another function from the same add‑in using the ID obtained above.
                // workbook.Worksheets.RegisterAddInFunction(functionId, "AnotherFunc");

                // 3. Populate some sample data that the custom function will use.
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["A3"].PutValue(30);

                // 4. Assign a formula that calls the custom function.
                //    Example formula: =MyCustomFunc(A1, A2, A3)
                //    The formula string must start with an equal sign.
                cells["B1"].Formula = "=MyCustomFunc(A1, A2, A3)";

                // 5. Force calculation of all formulas in the workbook.
                workbook.CalculateFormula();

                // 6. Retrieve and display the result of the custom function.
                Console.WriteLine($"Result of MyCustomFunc in B1: {cells["B1"].Value}");

                // 7. Save the workbook to verify that the formula is persisted.
                string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "CustomFunctionDemo.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while working with Aspose.Cells:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}