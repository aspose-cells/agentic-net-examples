// Title: How to add a bold RichTextPortion to part of a cell's text using Aspose.Cells for .NET (C#)
// Common Searches: c# aspose.cells make only part of a cell bold | using characters method to bold a substring in an Excel cell with Aspose.Cells | how to apply rich text formatting to a specific word in a cell using Aspose.Cells .NET | set bold style for a word inside cell A1 with Aspose.Cells C# example | partial text formatting in an Excel workbook using Aspose.Cells API
// Tags: characters method bold formatting Aspose.Cells | richtextportion partial styling Excel .NET | apply bold to substring cell Aspose.Cells | excel cell partial text formatting C# | Aspose.Cells set font bold for specific characters

using System;
using Aspose.Cells;

namespace RichTextPortionDemo
{
    // The example creates a new Workbook, writes "Hello World" to cell A1, then uses the Characters method to apply bold formatting only to the word "World" (starting at index 6, length 5), and saves the file as RichTextPortionBoldDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Target cell that will contain the text
                Cell targetCell = worksheet.Cells["A1"];
                targetCell.PutValue("Hello World"); // full text

                // Apply bold formatting to the word "World"
                // "Hello " is 6 characters, so start at index 6 with length 5
                targetCell.Characters(6, 5).Font.IsBold = true;

                // Save the workbook to verify the result
                string outputPath = "RichTextPortionBoldDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Cell A1 now contains: \"Hello World\" with \"World\" in bold.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
