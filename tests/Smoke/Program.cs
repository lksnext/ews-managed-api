using System.Net;
using System.Xml.Linq;
using Microsoft.Exchange.WebServices.Data;

XNamespace messages = "http://schemas.microsoft.com/exchange/services/2006/messages";
XNamespace types = "http://schemas.microsoft.com/exchange/services/2006/types";
var builder = WebApplication.CreateBuilder(args);
builder.WebHost.ConfigureKestrel(options => options.Listen(IPAddress.Loopback, 0));
await using var app = builder.Build();
var requests = new System.Collections.Concurrent.ConcurrentQueue<XElement>();
app.MapPost("/EWS/Exchange.asmx", async (HttpRequest request) =>
{
    var doc = await XDocument.LoadAsync(request.Body, LoadOptions.None, request.HttpContext.RequestAborted);
    var action = doc.Descendants(XName.Get("Body", "http://schemas.xmlsoap.org/soap/envelope/")).Single().Elements().Single();
    requests.Enqueue(action);
    var operation = action.Name.LocalName;
    var content = operation switch
    {
        "CreateItem" => """<m:Items><t:Message><t:ItemId Id="draft" ChangeKey="v1"/><t:Attachments><t:FileAttachment><t:AttachmentId Id="file1"/></t:FileAttachment><t:FileAttachment><t:AttachmentId Id="file2"/></t:FileAttachment></t:Attachments></t:Message></m:Items>""",
        "CreateAttachment" => """<m:Attachments><t:FileAttachment><t:AttachmentId Id="file" RootItemId="draft" RootItemChangeKey="v2"/></t:FileAttachment></m:Attachments>""",
        "SendItem" => "",
        _ => throw new InvalidOperationException(operation)
    };
    var count = operation == "CreateAttachment" ? action.Descendants(types + "FileAttachment").Count() : 1;
    var responses = string.Concat(Enumerable.Repeat($"""
        <m:{operation}ResponseMessage ResponseClass="Success">
          <m:ResponseCode>NoError</m:ResponseCode>{content}
        </m:{operation}ResponseMessage>
        """, count));
    return Results.Text($"""
        <?xml version="1.0" encoding="utf-8"?>
        <s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/"
                    xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages"
                    xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">
          <s:Header>
            <t:ServerVersionInfo MajorVersion="15" MinorVersion="0" MajorBuildNumber="847" MinorBuildNumber="32" Version="V2_10"/>
          </s:Header>
          <s:Body>
            <m:{operation}Response>
              <m:ResponseMessages>{responses}</m:ResponseMessages>
            </m:{operation}Response>
          </s:Body>
        </s:Envelope>
        """, "text/xml");
});
await app.StartAsync();
try
{
    var service = new ExchangeService(ExchangeVersion.Exchange2013_SP1)
    {
        Url = new Uri(app.Urls.Single() + "/EWS/Exchange.asmx"),
        Credentials = new WebCredentials("test", "dummy", "local"),
        Timeout = 10000
    };
    const string html = "<p>Hello</p><img src='cid:logo'>";
    var mail = new EmailMessage(service) { Subject = "Smoke", Body = new MessageBody(BodyType.HTML, html) };
    mail.ToRecipients.Add("test@example.invalid");
    mail.Attachments.AddFileAttachment("sample.txt", "hello"u8.ToArray());
    var logo = mail.Attachments.AddFileAttachment("logo.png", new byte[] { 1, 2, 3 });
    logo.ContentId = "logo";
    logo.IsInline = true;
    mail.SendAndSaveCopy();

    var item = requests.Single(x => x.Name == messages + "CreateItem");
    var send = requests.Single(x => x.Name == messages + "SendItem");
    var files = item.Descendants(types + "FileAttachment").ToDictionary(f => f.Element(types + "Name").Value);
    if ((string)item.Attribute("MessageDisposition") != "SaveOnly" ||
        !(bool)send.Attribute("SaveItemToFolder") ||
        (string)send.Descendants(types + "ItemId").Single().Attribute("Id") != "draft" ||
        item.Descendants(types + "Body").Single().Value != html ||
        item.Descendants(types + "EmailAddress").Single().Value != "test@example.invalid" ||
        files["sample.txt"].Element(types + "Content").Value != "aGVsbG8=" ||
        files["logo.png"].Element(types + "Content").Value != "AQID" ||
        files["logo.png"].Element(types + "ContentId").Value != "logo" ||
        !(bool)files["logo.png"].Element(types + "IsInline"))
        throw new InvalidOperationException("Unexpected EWS request.");

    Console.WriteLine("PASS: SendAndSaveCopy with HTML, attachment and inline content.");
}
finally
{
    await app.StopAsync();
}
