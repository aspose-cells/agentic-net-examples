using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            const string templatePath = "Template.xlsx";
            const string outputPath = "ClonedWorkbook.xlsx";

            // Verify that the template file exists to avoid FileNotFoundException
            if (!File.Exists(templatePath))
            {
                Console.WriteLine($"Template file not found: {templatePath}");
                return;
            }

            // Load the template workbook
            Workbook templateWorkbook = new Workbook(templatePath);

            // Create a new empty workbook
            Workbook newWorkbook = new Workbook();

            // Clone built‑in document properties from the template to the new workbook
            var srcProps = templateWorkbook.BuiltInDocumentProperties;
            var destProps = newWorkbook.BuiltInDocumentProperties;

            destProps.Author = srcProps.Author;
            destProps.Title = srcProps.Title;
            destProps.Subject = srcProps.Subject;
            destProps.Keywords = srcProps.Keywords;
            destProps.Comments = srcProps.Comments;
            destProps.Category = srcProps.Category;
            destProps.Manager = srcProps.Manager;
            destProps.Company = srcProps.Company;
            destProps.CreatedTime = srcProps.CreatedTime;
            destProps.LastPrinted = srcProps.LastPrinted;
            destProps.LastSavedTime = srcProps.LastSavedTime;
            destProps.Version = srcProps.Version;
            destProps.ContentStatus = srcProps.ContentStatus;
            destProps.ContentType = srcProps.ContentType;
            destProps.Language = srcProps.Language;
            destProps.RevisionNumber = srcProps.RevisionNumber;

            // Save the new workbook with cloned properties
            newWorkbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully: {outputPath}");
        }
        catch (Exception ex)
        {
            // Log any unexpected errors
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}