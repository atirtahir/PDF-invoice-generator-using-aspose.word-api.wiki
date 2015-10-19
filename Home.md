# Stand-alone ASP.NET web application that generates invoices in PDF using Aspose.Words for .NET from user input
## # Introduction:
Aspose.Words.Asp.Net is a web based application to generate PDF invoices online, invoice sender will input product name, details, price and his company’s log and press generate invoice button and invoice will be generated.
## # About Aspose.Words: 
Aspose.Words for .NET is an advanced component and class library for .NET that enables you to perform a wide range of document processing tasks directly within your .NET applications.Aspose.Words for .NET supports DOC, OOXML, RTF, HTML, OpenDocument, PDF, XPS, EPUB and other formats. With Aspose.Words you can view, generate, modify, convert, render and print documents without using Microsoft Word.
## Designing a MailMerge Template
You need to design a template for the invoices, add MergeFields so that you can merge them with user's input programmatically.
## Adding References: 
Before you take the leap, get a few things in order, all you need to do is, add a reference of Aspose.Words using package manager console in visual studio.

Install-Package Aspose.Words

## Design a Web Form
Design a simple web input form, where invoice sender will input important information, like this,
https://www.dropbox.com/s/eyclz46wiowb8c1/form.PNG?dl=0
## Generate Invoice in PDF: 
Initiate new objects 
Document doc = new Document();
and
DocumentBuilder builder = new DocumentBuilder(doc);
Define path where invoice will be saved, design a simple format for the invoice, map user’s entered information in the template.

  	    builder.StartTable();
            builder.InsertCell();
            builder.Writeln("Item(s)");
            builder.InsertCell();
            builder.Writeln("Quantity");
            builder.InsertCell();
            builder.Writeln("Price");
            builder.EndRow();

            builder.InsertCell();
            builder.Writeln(item1.Value);
            builder.InsertCell();
            builder.Writeln(qty1.Value);
            builder.InsertCell();
            builder.Writeln(price1.Value);
            builder.EndRow();

            builder.InsertCell();
            builder.Writeln(item2.Value);
            builder.InsertCell();
            builder.Writeln(qty2.Value);
            builder.InsertCell();
            builder.Writeln(price2.Value);
            builder.EndRow();
            builder.InsertCell();
            builder.Writeln(item3.Value);
            builder.InsertCell();
            builder.Writeln(qty3.Value);
            builder.InsertCell();
            builder.Writeln(price3.Value);
            builder.EndRow();
            builder.EndTable();

             builder.Writeln("Thanks");
            builder.Writeln("Project Manager");

Add logo on the invoice
         if (Request.Files.Count > 0)
{
         var file2 = Request.Files[0];

         if (file2 != null && file2.ContentLength > 0)
         {

                    var fileName = Path.GetFileName(file2.FileName);
                    var pathOfLogo = Path.Combine(Server.MapPath("~/App_Data/"), fileName);
                    file2.SaveAs(pathOfLogo);
                    builder.InsertBreak(BreakType.LineBreak);

                    //upload logo to the doc
                    System.Drawing.Image image = System.Drawing.Image.FromFile(pathOfLogo);
                    builder.MoveToDocumentStart();
                    builder.InsertBreak(BreakType.LineBreak);
                    builder.PageSetup.Orientation = Aspose.Words.Orientation.Portrait;
                    builder.InsertImage(image);
                }
}

Saving the invoice 

 string filename = "Invoice.pdf";

 Response.Redirect("~/Files/"+filename+"");

As you will press the generate invoice button, invoice will appear in browser in same tab, you can view it, print it or download it to your desired location.
* Generated PDF Invoice: 
https://www.dropbox.com/s/92juw3ss1fk8l2q/pdf.PNG?dl=0
* Facing missing reference errors:
If you face errors like missing references, then it's mean you need to update your nuget package, right click on solution and select "enable nuget package restore", then build it again.