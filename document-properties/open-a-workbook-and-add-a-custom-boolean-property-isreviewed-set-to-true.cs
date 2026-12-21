// Title: How to add or update a custom Boolean document property named IsReviewed in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add a Boolean custom property called IsReviewed to an Excel file | how to set a custom document property to true in a .xlsx using Aspose.Cells | remove an existing custom property before adding a new one with Aspose.Cells .NET | programmatically create or update a Boolean property in a workbook via Aspose.Cells | save an Excel workbook after modifying its custom document properties in C#
// Tags: Aspose.Cells custom boolean property addition | C# custom document property removal Aspose.Cells | update IsReviewed property in Excel workbook | persist custom property changes with SaveFormat.Xlsx | manage CustomDocumentPropertyCollection in .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

// The example opens an existing Excel file (or creates a new workbook), removes any existing "IsReviewed" custom property, adds a Boolean custom document property named "IsReviewed" set to true, and saves the workbook as an XLSX file using Aspose.Cells for .NET.
class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        Workbook workbook = null;

        try
        {
            // Open existing workbook if it exists; otherwise create a new one
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Opened workbook \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook.");
            }

            // Access the custom document property collection
            CustomDocumentPropertyCollection customProps = workbook.CustomDocumentProperties;

            // If the property already exists, remove it to avoid duplicates
            if (customProps.Contains("IsReviewed"))
            {
                customProps.Remove("IsReviewed");
                Console.WriteLine("Existing \"IsReviewed\" property removed.");
            }

            // Add the Boolean custom property "IsReviewed" and set it to true
            customProps.Add("IsReviewed", true);
            Console.WriteLine("Custom Boolean property \"IsReviewed\" added with value true.");

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
