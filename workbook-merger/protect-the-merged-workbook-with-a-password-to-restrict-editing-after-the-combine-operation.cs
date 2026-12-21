// Title: Combine multiple Excel workbooks and apply structure password protection with Aspose.Cells for .NET (C#)
// Common Searches: C# combine several Excel files into one workbook and protect its structure with a password using Aspose.Cells | Aspose.Cells .NET protect merged workbook from editing after Combine operation | Set workbook structure protection password after merging workbooks in C# | Save combined Excel workbook with password‑protected structure using Aspose.Cells | Prevent sheet modifications in a merged workbook with Aspose.Cells Protect method
// Tags: Aspose.Cells workbook combine C# | Aspose.Cells protect structure password | merged workbook password protection .NET | combine Excel files lock structure Aspose | Workbook.Protect Structure Aspose.Cells | save combined workbook as xlsx Aspose

using System;
using System.IO;
using Aspose.Cells;

// The example loads the first Excel file as a base workbook, iteratively combines additional workbooks using Workbook.Combine, applies structure protection with a password via Workbook.Protect, and saves the protected merged workbook as an XLSX file.
class Program
{
    static void Main(string[] args)
    {
        // Expected arguments:
        //   args[0] - path where the merged workbook will be saved
        //   args[1..n] - paths of the workbooks to be combined
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <outputWorkbookPath> <inputWorkbook1> [<inputWorkbook2> ...]");
            return;
        }

        string outputPath = args[0];
        string[] inputFiles = new string[args.Length - 1];
        Array.Copy(args, 1, inputFiles, 0, inputFiles.Length);

        // Verify that each input file exists before proceeding
        foreach (string file in inputFiles)
        {
            if (!File.Exists(file))
            {
                Console.WriteLine($"Error: Input file not found - {file}");
                return;
            }
        }

        try
        {
            // Load the first workbook; it will serve as the base workbook
            Workbook mergedWorkbook = new Workbook(inputFiles[0]);

            // Combine the remaining workbooks into the base workbook
            for (int i = 1; i < inputFiles.Length; i++)
            {
                Workbook wbToCombine = new Workbook(inputFiles[i]);
                mergedWorkbook.Combine(wbToCombine);
            }

            // Protect the merged workbook's structure with a password
            // ProtectionType.Structure prevents adding, deleting, renaming, moving, or hiding worksheets
            string password = "MySecretPassword";
            mergedWorkbook.Protect(ProtectionType.Structure, password);

            // Save the protected workbook to the specified output path
            mergedWorkbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Successfully merged and protected workbook saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
