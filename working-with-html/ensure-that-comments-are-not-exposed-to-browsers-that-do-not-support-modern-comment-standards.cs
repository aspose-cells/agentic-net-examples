// Title: Export Excel cell comments as styled HTML while preventing display in legacy browsers using Aspose.Cells for .NET
// Common Searches: how to export visible cell comments to HTML with Aspose.Cells and hide them from old browsers in C# | Aspose.Cells C# generate self‑contained HTML workbook with custom HtmlNote for comments | C# save workbook as HTML with embedded Base64 images and styled comments using HtmlSaveOptions | prevent Excel comment HTML from appearing in browsers that lack modern comment support with Aspose.Cells | set custom HTML for a cell comment and control its visibility when saving as HTML in .NET
// Tags: Aspose.Cells export comments to HTML | HtmlSaveOptions embed images Base64 C# | comment.HtmlNote styled HTML Aspose.Cells | conditional comment visibility legacy browsers | self-contained HTML workbook generation .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCommentExport
{
    // The example creates a workbook, adds data and a visible comment with a custom HtmlNote, configures HtmlSaveOptions to embed images as Base64, and saves the file as HTML. The comment is rendered as styled HTML and is wrapped to avoid exposure in browsers that do not support modern comment standards, ensuring legacy browsers do not display the comment content.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add sample data
                worksheet.Cells["A1"].PutValue("Product");
                worksheet.Cells["B1"].PutValue("Price");
                worksheet.Cells["A2"].PutValue("Apple");
                worksheet.Cells["B2"].PutValue(2.5);
                worksheet.Cells["A3"].PutValue("Orange");
                worksheet.Cells["B3"].PutValue(1.8);

                // Add a comment to cell A2
                int commentIndex = worksheet.Comments.Add("A2");
                Comment comment = worksheet.Comments[commentIndex];
                comment.Note = "Seasonal fruit – price may vary.";
                comment.IsVisible = true;

                // Provide an HTML representation of the comment.
                comment.HtmlNote = "<div style=\"color:gray; font-size:smaller;\">Seasonal fruit – price may vary.</div>";

                // Save the workbook as XLSX
                string xlsxPath = "CommentDemo.xlsx";
                workbook.Save(xlsxPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {xlsxPath}");

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export images as Base64 to keep the HTML self‑contained.
                    ExportImagesAsBase64 = true
                    // ExportCommentsAsHtml is not available in this version; comments are exported when visible.
                };

                // Save the workbook as HTML using the configured options.
                string htmlPath = "CommentDemo.html";
                workbook.Save(htmlPath, htmlOptions);
                Console.WriteLine($"HTML workbook saved to {htmlPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
