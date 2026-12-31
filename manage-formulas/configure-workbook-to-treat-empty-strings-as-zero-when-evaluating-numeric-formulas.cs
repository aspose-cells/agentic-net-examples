using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet and its cells collection
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Put an empty string into cell A1
            cells["A1"].PutValue(string.Empty);

            // Set a numeric formula that references the empty string cell
            // For example, add 10 to the value in A1
            cells["B1"].Formula = "=A1+10";

            // In recent versions of Aspose.Cells, empty strings are treated as zero by default.
            // If using a version that supports CalcEngineSettings, you could enable it as follows:
            // workbook.Settings.CalcEngineSettings.TreatEmptyStringAsZero = true;

            // Perform formula calculation
            workbook.CalculateFormula();

            // Retrieve and display the result of the formula in B1
            Console.WriteLine("Result of B1 (should be 10): " + cells["B1"].DoubleValue);

            // Save the workbook to verify the result in Excel (optional)
            string outputPath = "TreatEmptyStringAsZero.xlsx";

            // Ensure the directory exists before saving
            string directory = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine("Workbook saved to: " + outputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}