// Title: How to delete the custom document property "IsReviewed" from an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells remove custom document property from .xlsx file | Delete obsolete custom property IsReviewed with Aspose.Cells API | Programmatically clear custom metadata in an Excel workbook using Aspose.Cells .NET | Aspose.Cells workbook custom properties Remove method example | Check and delete a specific custom property in an Excel file using C#
// Tags: Aspose.Cells remove custom document property | C# delete Excel custom property | custom property IsReviewed removal Aspose | Workbook custom properties API | Aspose.Cells metadata cleanup

using System;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace RemoveCustomPropertyDemo
{
    // The example loads an Excel workbook, inspects its custom document properties for the "IsReviewed" entry, removes the property using the Remove method (with an index‑based fallback), and saves the cleaned workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Fallback to default file names in the current directory
                inputPath = "InputWorkbook.xlsx";
                outputPath = "OutputWorkbook.xlsx";

                Console.WriteLine("Usage: RemoveCustomPropertyDemo <inputPath> <outputPath>");
                Console.WriteLine($"No arguments supplied. Using default files:");
                Console.WriteLine($"  Input : {inputPath}");
                Console.WriteLine($"  Output: {outputPath}");
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded from \"{inputPath}\".");

                // Access the custom document properties collection.
                // The collection is available via the Worksheets property.
                CustomDocumentPropertyCollection customProps = workbook.Worksheets.CustomDocumentProperties;

                // Check if the property "IsReviewed" exists
                if (customProps.Contains("IsReviewed"))
                {
                    // Remove the property. The collection supports Remove(string name).
                    // If a Remove(string) overload is not available, fallback to index based removal.
                    try
                    {
                        customProps.Remove("IsReviewed");
                        Console.WriteLine("Custom property \"IsReviewed\" removed successfully.");
                    }
                    catch (MissingMethodException)
                    {
                        // Fallback: locate the property by name and remove by index
                        DocumentProperty prop = customProps["IsReviewed"];
                        int index = customProps.IndexOf(prop);
                        if (index >= 0)
                        {
                            customProps.RemoveAt(index);
                            Console.WriteLine("Custom property \"IsReviewed\" removed via index.");
                        }
                        else
                        {
                            Console.WriteLine("Failed to locate the index of \"IsReviewed\" for removal.");
                        }
                    }
                }
                else
                {
                    Console.WriteLine("Custom property \"IsReviewed\" does not exist. No action taken.");
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Modified workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
