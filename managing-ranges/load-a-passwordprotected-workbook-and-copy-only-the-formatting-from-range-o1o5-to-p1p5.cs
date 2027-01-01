using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Input parameters – adjust these paths and password as needed
        string inputFile = "PasswordProtected.xlsx";
        string outputFile = "FormattedCopy.xlsx";
        string password = "myPassword";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputFile))
        {
            Console.WriteLine($"Input file '{inputFile}' not found.");
            return;
        }

        // Load the workbook with the password
        LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
        {
            Password = password
        };

        Workbook workbook;
        try
        {
            workbook = new Workbook(inputFile, loadOptions);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
            return;
        }

        // Work with the first worksheet (change index if needed)
        Worksheet worksheet = workbook.Worksheets[0];

        // Use fully qualified Aspose.Cells.Range to avoid ambiguity with System.Range
        Aspose.Cells.Range srcRange = worksheet.Cells.CreateRange("O1:O5");
        Aspose.Cells.Range destRange = worksheet.Cells.CreateRange("P1:P5");

        // Copy only the formatting (style) from source to destination
        destRange.CopyStyle(srcRange);

        // Save the modified workbook
        try
        {
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}