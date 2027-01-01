// Title: Add a Microsoft XML v6.0 (MSXML6) reference to a VBA project in an .xlsm workbook with Aspose.Cells for .NET (C#)
// Common Searches: how to programmatically add MSXML6 reference to Excel VBA project using Aspose.Cells C# | C# example for inserting a VBA reference to Microsoft XML v6.0 in a macro‑enabled workbook | Aspose.Cells VbaProject add registered reference for XML parsing in .xlsm file | create VBA module that uses DOMDocument60 via Aspose.Cells .NET API | register external COM library in Excel VBA project with Aspose.Cells code
// Tags: Aspose.Cells VbaProject add registered reference | register MSXML6 type library in Excel VBA via C# | generate VBA class module with XML DOMDocument60 using Aspose.Cells | create macro‑enabled .xlsm workbook programmatically | add COM library reference to VBA project with Aspose.Cells API

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaXmlReferenceDemo
{
    // The C# program creates a macro‑enabled .xlsm workbook, accesses its VBA project, registers the Microsoft XML v6.0 (MSXML6) type library, inserts a VBA class module that parses XML with DOMDocument60, and saves the workbook to the desktop.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for temporary and final workbooks
            string tempPath = Path.Combine(Path.GetTempPath(), "TempVbaWorkbook.xlsm");
            string finalPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "VbaWorkbookWithXmlReference.xlsm");

            try
            {
                // 1. Create a new workbook (initially without a VBA project)
                Workbook wb = new Workbook();

                // 2. Save as a macro-enabled workbook to force creation of a VBA project
                wb.Save(tempPath, SaveFormat.Xlsm);

                // 3. Reload the workbook so that the VBA project is available
                wb = new Workbook(tempPath);

                // 4. Access the VBA project
                VbaProject vbaProject = wb.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("Failed to obtain VBA project.");
                    return;
                }

                // 5. Add a reference to Microsoft XML, v6.0 (MSXML6) library
                // The LIBID for MSXML6 Type Library (example value, adjust if necessary)
                string referenceName = "Microsoft XML, v6.0";
                string libId = "*\\G{F5078F32-C551-11D3-89B9-0000F81FE221}#6.0#0#C:\\Windows\\System32\\msxml6.dll#MSXML 6.0 Type Library";

                int refIndex = vbaProject.References.AddRegisteredReference(referenceName, libId);
                Console.WriteLine($"Added VBA reference '{referenceName}' at index {refIndex}.");

                // 6. Add a VBA module that demonstrates XML parsing using the added reference
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "XmlHelper");
                VbaModule xmlModule = vbaProject.Modules[moduleIndex];
                xmlModule.Codes = @"
Option Explicit

Public Sub ParseXml()
    Dim xmlDoc As New MSXML2.DOMDocument60
    xmlDoc.async = False
    xmlDoc.validateOnParse = False

    Dim xmlString As String
    xmlString = ""<root><item>Value1</item><item>Value2</item></root>""

    If xmlDoc.LoadXML(xmlString) Then
        Dim nodeList As IXMLDOMNodeList
        Set nodeList = xmlDoc.SelectNodes(""/root/item"")

        Dim i As Long
        For i = 0 To nodeList.length - 1
            MsgBox ""Item "" & i + 1 & "": "" & nodeList.item(i).text
        Next i
    Else
        MsgBox ""Failed to load XML: "" & xmlDoc.parseError.reason
    End If
End Sub
";

                Console.WriteLine($"Added VBA module '{xmlModule.Name}' with XML parsing code.");

                // 7. Save the final workbook
                wb.Save(finalPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved successfully to: {finalPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up temporary file
                if (File.Exists(tempPath))
                {
                    try { File.Delete(tempPath); } catch { /* ignore */ }
                }
            }
        }
    }
}
