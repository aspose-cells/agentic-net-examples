// Title: Delete column F from an Excel worksheet and save as PDF using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells delete column F from Excel and convert to PDF | Remove a specific column in an Excel file and export to PDF with Aspose.Cells .NET | Aspose.Cells example to delete a column and save workbook as PDF in C# | How to programmatically delete column F in an Excel workbook using Aspose.Cells and generate PDF | Aspose.Cells .NET code to delete a column and output a PDF file
// Tags: delete column Aspose.Cells C# | worksheet.Cells.DeleteColumn usage | Aspose.Cells column removal PDF export | Excel to PDF conversion SaveFormat.Pdf | modify worksheet then save as PDF .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// This C# example loads an Excel workbook, deletes column F (zero‑based index 5) from the first worksheet using Aspose.Cells, and then saves the modified workbook directly as a PDF file. It includes basic file existence checks and exception handling.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath;
        string outputPath = "output.pdf";

        if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
        {
            inputPath = args[0];
        }
        else
        {
            // Default input file name; ensure it exists in the working directory
            inputPath = "input.xlsx";
        }

        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (you can modify this to target a specific sheet)
            Worksheet worksheet = workbook.Worksheets[0];

            // Column F corresponds to index 5 (zero‑based). Delete the entire column.
            // Cells.DeleteColumn removes the column and shifts remaining columns left.
            worksheet.Cells.DeleteColumn(5);

            // Save the modified workbook as PDF.
            // Using the overload that accepts a SaveFormat enum.
            workbook.Save(outputPath, SaveFormat.Pdf);

            Console.WriteLine($"Successfully deleted column F and saved PDF to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
