// Title: C# unit test to verify that ContentTypeProperty.IsNillable remains true after saving and reloading an Excel workbook with Aspose.Cells
// Common Searches: c# aspose.cells unit test verify IsNillable flag persists after workbook save | how to assert ContentTypeProperty.IsNillable is true after reloading Excel file in .NET | example of testing custom content type property nillable attribute with Aspose.Cells | saving workbook with ContentTypeProperties and checking IsNillable in C# | Aspose.Cells ContentTypeProperties unit testing pattern for flag persistence
// Tags: ContentTypeProperty nillable attribute persistence | Aspose.Cells workbook save unit test | C# verify content type property flag after reload | Excel workbook temporary file cleanup in tests | Aspose.Cells ContentTypeProperties testing example

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

// The sample creates a temporary Excel workbook, adds a ContentTypeProperty named "Admin", sets its IsNillable property to true, saves the workbook, reloads it, and asserts that the IsNillable flag is still true, then cleans up the temporary file.
public class ContentTypePropertyTests
{
    public void IsNillable_ShouldBeTrue_AfterSaving()
    {
        string tempFile = Path.Combine(Path.GetTempPath(), "IsNillableTest.xlsx");
        try
        {
            // Create a new workbook and add a content type property
            Workbook workbook = new Workbook();
            workbook.ContentTypeProperties.Add("Admin", "Aspose", "text");

            // Set IsNillable to true
            ContentTypeProperty property = workbook.ContentTypeProperties["Admin"];
            property.IsNillable = true;

            // Save the workbook
            workbook.Save(tempFile);

            // Load the workbook and verify the flag
            Workbook loadedWorkbook = new Workbook(tempFile);
            ContentTypeProperty loadedProperty = loadedWorkbook.ContentTypeProperties["Admin"];

            if (!loadedProperty.IsNillable)
                throw new Exception("IsNillable flag should be true after saving and loading the workbook.");
        }
        finally
        {
            // Clean up the temporary file
            if (File.Exists(tempFile))
            {
                try
                {
                    File.Delete(tempFile);
                }
                catch
                {
                    // Ignored – cleanup failure should not crash the test
                }
            }
        }
    }
}

public class Program
{
    public static void Main(string[] args)
    {
        var testInstance = new ContentTypePropertyTests();
        try
        {
            testInstance.IsNillable_ShouldBeTrue_AfterSaving();
            Console.WriteLine("Test passed: IsNillable flag is true after saving.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Test failed: {ex.Message}");
        }
    }
}
