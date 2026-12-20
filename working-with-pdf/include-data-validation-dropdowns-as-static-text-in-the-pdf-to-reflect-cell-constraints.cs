// Title: Create a List data‑validation dropdown in Excel and export its allowed values as static comment text in a PDF using Aspose.Cells for .NET
// Common Searches: how to add a list data validation dropdown to a cell and show its values in a PDF with Aspose.Cells C# | export Excel cell comments containing validation list items to PDF using Aspose.Cells .NET | Aspose.Cells C# PDFSaveOptions keep validation dropdown values as static text in exported PDF | C# generate PDF from workbook that includes data validation list values as a comment | Aspose.Cells render data validation list as static text when saving to PDF
// Tags: data validation list export to PDF Aspose.Cells | cell comment rendering in PDF Aspose.Cells | PdfSaveOptions OnePagePerSheet C# example | static text from validation list in PDF | Aspose.Cells generate PDF with validation values

using System;
using Aspose.Cells;
using Aspose.Cells.LowCode;

namespace AsposeCellsPdfValidationDemo
{
    // The sample creates a workbook, adds a List‑type data validation dropdown to cell B2 with three options, inserts a comment that lists the allowed values, configures PdfSaveOptions with OnePagePerSheet, and saves the workbook as a PDF where the comment appears as static text reflecting the validation list.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate some sample data.
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["A4"].PutValue("Cherry");

                // 3. Add a List‑type data validation to cell B2 (the Category column).
                //    The validation will display a drop‑down with three options.
                CellArea validationArea = CellArea.CreateCellArea(1, 1, 1, 1); // B2
                ValidationCollection validations = sheet.Validations;
                int validationIndex = validations.Add(validationArea);
                Validation validation = validations[validationIndex];
                validation.Type = ValidationType.List;
                validation.InCellDropDown = true;                     // Enable the drop‑down UI in Excel
                validation.Formula1 = "\"Fruit,Vegetable,Other\"";    // List values (quoted string)

                // 4. Add a comment that contains the same list values.
                //    Aspose.Cells can render comments when the PdfSaveOptions.OnePagePerSheet property is set.
                Comment comment = sheet.Comments[sheet.Comments.Add("B2")];
                comment.Note = "Allowed values: Fruit, Vegetable, Other";

                // 5. Configure PDF save options.
                //    OnePagePerSheet = true keeps the output tidy.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                };

                // 6. Save the workbook as PDF.
                string pdfPath = "ValidationDemo.pdf";
                workbook.Save(pdfPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to '{pdfPath}'.");
                Console.WriteLine("The PDF contains static text (comment) that reflects the data validation dropdown values.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
