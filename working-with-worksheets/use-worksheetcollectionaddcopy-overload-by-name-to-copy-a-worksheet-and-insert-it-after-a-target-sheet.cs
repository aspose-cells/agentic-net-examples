// Title: Copy a worksheet by name with WorksheetCollection.AddCopy and insert it after another sheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy worksheet by name and place it after a specific sheet | How to use WorksheetCollection.AddCopy overload to duplicate a sheet and set its position in a workbook | Move a copied worksheet to a target index with Aspose.Cells .NET API | Insert a duplicated worksheet after SheetA in a C# Aspose.Cells workbook | Reorder worksheets after copying a sheet using Aspose.Cells for .NET
// Tags: AddCopy overload using sheet identifier | insert duplicated sheet at target index | Worksheet.MoveTo for sheet positioning | reorder workbook sheets after copy | export workbook as XLSX with Aspose.Cells

using System;
using Aspose.Cells;

namespace WorksheetCopyDemo
{
    // The example creates a workbook, adds three sheets (SheetA, SheetB, SheetC), fills SheetB with data, copies SheetB using the WorksheetCollection.AddCopy overload that accepts a sheet name, renames the copy, moves the copied sheet to immediately follow SheetA, prints the final sheet order, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Add initial worksheets
            Worksheet sheetA = workbook.Worksheets.Add("SheetA");
            Worksheet sheetB = workbook.Worksheets.Add("SheetB");
            Worksheet sheetC = workbook.Worksheets.Add("SheetC");

            // Populate the source worksheet with sample data
            sheetB.Cells["A1"].PutValue("Original SheetB");
            sheetB.Cells["B2"].PutValue(123);

            // Copy SheetB by name using AddCopy overload
            int copiedIndex = workbook.Worksheets.AddCopy("SheetB");
            Worksheet copiedSheet = workbook.Worksheets[copiedIndex];
            copiedSheet.Name = "SheetB_Copy";

            // Insert the copied sheet after SheetA
            int targetIndex = workbook.Worksheets["SheetA"].Index;
            // Desired position is targetIndex + 1
            copiedSheet.MoveTo(targetIndex + 1);

            // Output the final worksheet order for verification
            Console.WriteLine("Worksheet order after insertion:");
            foreach (Worksheet ws in workbook.Worksheets)
            {
                Console.WriteLine($"{ws.Index}: {ws.Name}");
            }

            // Save the workbook
            string outputPath = "WorksheetCopyInsertDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
    }
}
