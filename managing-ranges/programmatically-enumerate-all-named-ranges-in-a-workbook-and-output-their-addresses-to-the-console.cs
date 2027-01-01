// Title: How to enumerate all named ranges in an Excel workbook and display their addresses with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells list all defined names in an Excel file | retrieve addresses of named ranges using Aspose.Cells .NET | enumerate workbook named ranges and print to console in C# | Aspose.Cells get named range address programmatically | list named ranges in a .xlsx file with Aspose.Cells C# example
// Tags: Aspose.Cells enumerate named ranges | C# get named range addresses | Aspose.Cells GetNamedRanges API | list defined names Excel .NET | output range address console Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace EnumerateNamedRanges
{
    // The sample loads an existing Excel workbook (or creates a demo file with two named ranges if the file is missing), then uses Workbook.Worksheets.GetNamedRanges() to retrieve every defined Range object. It iterates through the collection, extracts each range's Name (or marks it as <unnamed>) and its A1‑style Address, and writes the information to the console, with error handling via try‑catch.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path.
            string workbookPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                workbookPath = args[0];
            }
            else
            {
                // Default path – you can change this to point to an existing file.
                workbookPath = "sample.xlsx";
            }

            try
            {
                Workbook workbook;

                if (File.Exists(workbookPath))
                {
                    // Load the existing workbook.
                    workbook = new Workbook(workbookPath);
                }
                else
                {
                    // If the file does not exist, create a new workbook with a couple of named ranges for demonstration.
                    Console.WriteLine($"File \"{workbookPath}\" not found. Creating a demo workbook.");

                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];

                    // Populate some data.
                    sheet.Cells["A1"].PutValue("Item");
                    sheet.Cells["B1"].PutValue("Quantity");
                    sheet.Cells["A2"].PutValue("Apple");
                    sheet.Cells["B2"].PutValue(10);
                    sheet.Cells["A3"].PutValue("Banana");
                    sheet.Cells["B3"].PutValue(20);

                    // Create named ranges.
                    sheet.Cells.CreateRange("A2:B2").Name = "AppleData";
                    sheet.Cells.CreateRange("A3:B3").Name = "BananaData";

                    // Save the demo workbook so the user can inspect it later.
                    workbook.Save(workbookPath);
                    Console.WriteLine($"Demo workbook saved as \"{workbookPath}\".");
                }

                // Retrieve all named ranges defined in the workbook.
                Aspose.Cells.Range[] namedRanges = workbook.Worksheets.GetNamedRanges();

                if (namedRanges == null || namedRanges.Length == 0)
                {
                    Console.WriteLine("No named ranges were found in the workbook.");
                }
                else
                {
                    Console.WriteLine($"Found {namedRanges.Length} named range(s):");
                    foreach (Aspose.Cells.Range range in namedRanges)
                    {
                        // Some Range objects may have a null Name if they were created from external references.
                        string name = string.IsNullOrEmpty(range.Name) ? "<unnamed>" : range.Name;
                        // Address gives the A1-style address of the range.
                        string address = range.Address;
                        Console.WriteLine($"Name: {name}, Address: {address}");
                    }
                }
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
