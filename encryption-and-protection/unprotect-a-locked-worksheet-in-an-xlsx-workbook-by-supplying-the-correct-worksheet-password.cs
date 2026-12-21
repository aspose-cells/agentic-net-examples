// Title: How to unprotect a password‑protected worksheet in an XLSX file using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells unprotect worksheet with password example | remove worksheet protection from Excel file using Aspose.Cells .NET | programmatically unprotect a locked sheet in XLSX with Aspose.Cells | Aspose.Cells workbook load and unprotect specific worksheet C# | how to check worksheet IsProtected property in Aspose.Cells
// Tags: Aspose.Cells Unprotect worksheet method | C# unprotect Excel worksheet password | load XLSX workbook with Aspose.Cells | save unprotected workbook Aspose.Cells | check worksheet protection status Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The C# program loads a password‑protected XLSX workbook using Aspose.Cells, accesses the first worksheet, displays its initial IsProtected state, calls the Unprotect method with the correct password, shows the updated protection status, and saves the workbook as an unprotected file.
class Program
{
    static void Main(string[] args)
    {
        // Path to the input workbook (must exist)
        const string inputPath = "protected.xlsx";

        // Path to the output workbook after unprotecting
        const string outputPath = "unprotected.xlsx";

        // The password that protects the worksheet
        const string worksheetPassword = "mySecretPwd";

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Assume we want to unprotect the first worksheet.
            // Adjust the index or name as needed.
            Worksheet sheet = workbook.Worksheets[0];

            Console.WriteLine($"Worksheet \"{sheet.Name}\" initial protection status: {sheet.IsProtected}");

            // Attempt to unprotect using the supplied password
            sheet.Unprotect(worksheetPassword);

            Console.WriteLine($"Worksheet \"{sheet.Name}\" protection status after Unprotect call: {sheet.IsProtected}");

            // Save the unprotected workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
