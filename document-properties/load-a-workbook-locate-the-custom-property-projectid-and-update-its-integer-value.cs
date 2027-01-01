// Title: Update or create the integer custom property "ProjectId" in an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set integer value for custom document property ProjectId | Add missing custom property ProjectId to an Excel file using Aspose.Cells .NET | How to modify custom document properties in an existing workbook with Aspose.Cells | Update custom property value and save workbook as XLSX using Aspose.Cells C# | Check and create custom document property in Excel using Aspose.Cells API
// Tags: Aspose.Cells update custom document property | C# set integer custom property Excel | Aspose.Cells add missing custom property | modify workbook custom properties .NET | save workbook after property change Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace UpdateCustomProperty
{
    // Loads a workbook, checks for a custom document property named "ProjectId", adds it if missing, sets its integer value to the supplied argument, and saves the workbook to the specified output path.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 1. Input workbook path (e.g., "input.xlsx")
            // 2. Output workbook path (e.g., "output.xlsx")
            // 3. New integer value for the custom property "ProjectId"
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: UpdateCustomProperty <inputFile> <outputFile> <newProjectId>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string newValueStr = args[2];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            if (!int.TryParse(newValueStr, out int newProjectId))
            {
                Console.WriteLine($"Error: \"{newValueStr}\" is not a valid integer.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Access the custom document properties collection
                CustomDocumentPropertyCollection customProps = workbook.CustomDocumentProperties;

                // Try to locate the "ProjectId" property
                DocumentProperty projectIdProp = null;
                if (customProps.Contains("ProjectId"))
                {
                    projectIdProp = customProps["ProjectId"];
                }
                else
                {
                    // Property not found – create it
                    Console.WriteLine("Custom property \"ProjectId\" not found. Adding it.");
                    projectIdProp = customProps.Add("ProjectId", newProjectId);
                }

                // Update the value (ensure it's stored as an integer)
                projectIdProp.Value = newProjectId;

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully updated \"ProjectId\" to {newProjectId} and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
