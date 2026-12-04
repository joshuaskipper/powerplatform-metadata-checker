using Microsoft.Identity.Client;
using Microsoft.PowerPlatform.Dataverse.Client;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Messages;
using Microsoft.Xrm.Sdk.Metadata;
using Microsoft.Xrm.Sdk.Query;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;
using System.Net;
using System.Text;





var connectionString =
    "AuthType=ClientSecret;" +
    $"Url={Environment.GetEnvironmentVariable("EnvironmentURL")};" +
    $"ClientId={Environment.GetEnvironmentVariable("ClientId")};" +
    $"ClientSecret={Environment.GetEnvironmentVariable("ClientSecret")}";


using var client = new ServiceClient(connectionString);

/*

string clientId = Environment.GetEnvironmentVariable("PublicClientId");
string environmentUrl = Environment.GetEnvironmentVariable("EnvironmentURL");

var msalApp = PublicClientApplicationBuilder
    .Create(clientId)
    .WithAuthority(
        "https://login.microsoftonline.com/organizations")
    .WithDefaultRedirectUri()
    .Build();
async Task<string> GetAccessTokenAsync(string instanceUri)
{

    var scopes = new[]
    {
        $"{environmentUrl}/user_impersonation"
    };

    var accounts = await msalApp.GetAccountsAsync();
    var account = accounts.FirstOrDefault();
    if (account != null)
    {
        try
        {
            Console.WriteLine("Using existing Microsoft login...");

            var silentResult = await msalApp
                .AcquireTokenSilent(scopes, account)
                .ExecuteAsync();

            Console.WriteLine("Authentication successful!");
            Console.WriteLine($"User: {silentResult.Account?.Username}");
            Console.WriteLine($"Token expires: {silentResult.ExpiresOn.LocalDateTime}");
            Console.WriteLine();

            return silentResult.AccessToken;
        }
        catch (MsalUiRequiredException)
        {

        }
    }


    Console.WriteLine();
    Console.WriteLine("Opening Microsoft login...");
    Console.WriteLine();


    var interactiveResult = await msalApp
        .AcquireTokenInteractive(scopes)
        .WithPrompt(Prompt.SelectAccount)
        .ExecuteAsync();

    Console.WriteLine();
    Console.WriteLine("Authentication successful!");
    Console.WriteLine($"User: {interactiveResult.Account?.Username}");
    Console.WriteLine($"Token expires: {interactiveResult.ExpiresOn.LocalDateTime}");
    Console.WriteLine();

    return interactiveResult.AccessToken;
}

// Create the Dataverse ServiceClient using the interactive token provider.
using var client = new ServiceClient(
    new Uri(environmentUrl),
    GetAccessTokenAsync,
    true);
*/

int totalChecked = 0;
int totalIssues = 0;

//check for connection ref in solution
bool hasConnRef = false;

//check if connection is successful
if (!client.IsReady)
    throw new Exception(client.LastError);

Console.Write("Solution Logical Name: ");

string targetSolutionUniqueName = (Console.ReadLine() ?? string.Empty).Trim().ToLower();

var query = new QueryExpression("solutioncomponent")
{
    ColumnSet = new ColumnSet("componenttype", "objectid", "solutioncomponentid")
};

// associate the solution table and metadata 
var solutionLink = query.AddLink("solution", "solutionid", "solutionid", JoinOperator.Inner);
solutionLink.EntityAlias = "sol"; // Gives us an alias to read the fields later
solutionLink.Columns = new ColumnSet("friendlyname", "version", "description", "ismanaged");
solutionLink.LinkCriteria.AddCondition("uniquename", ConditionOperator.Equal, targetSolutionUniqueName);

var results = client.RetrieveMultiple(query);

List<Report> Reports = new List<Report>();

string? friendlyName = "";
string? version = "";
string? description = "";
bool? isManaged;

//Extract solution metadata 
if (results.Entities.Count > 0)
{
    var firstRecord = results.Entities[0];

    // Aliased values from a LinkEntity
    friendlyName = firstRecord.GetAttributeValue<AliasedValue>("sol.friendlyname")?.Value?.ToString() ?? "Unknown";
    version = firstRecord.GetAttributeValue<AliasedValue>("sol.version")?.Value?.ToString() ?? "Unknown";
    description = firstRecord.GetAttributeValue<AliasedValue>("sol.description")?.Value?.ToString() ?? "None";
    isManaged = (bool)(firstRecord.GetAttributeValue<AliasedValue>("sol.ismanaged")?.Value ?? false);

    Console.WriteLine("---------------------------------------------------");
    Console.WriteLine($" Engineering Review for: {targetSolutionUniqueName}");
    Console.WriteLine("---------------------------------------------------");
    Console.WriteLine($" Friendly Name : {friendlyName}");
    Console.WriteLine($" Version       : {version}");
    Console.WriteLine($" Is Managed    : {isManaged}");
    Console.WriteLine($" Description   : {description}");
    Console.WriteLine("---------------------------------------------------");
}

Console.WriteLine($"Found {results.Entities.Count} objects in solution '{targetSolutionUniqueName}':\n");
Console.WriteLine();

foreach (var record in results.Entities)
{
    var optionSetValue = record.GetAttributeValue<OptionSetValue>("componenttype");
    var displayName = record.GetAttributeValue<string>("displayname");

    if (optionSetValue == null)
        continue;

    var componentTypeValue = optionSetValue.Value;

    string componentName = "Unknown";

    switch (componentTypeValue)
    {
        case 1:
            componentName = "Entity (Table)";
            break;
        case 2:
            componentName = "Attribute (Column)";
            break;
        case 3:
            componentName = "Relationship";
            break;
        case 10:
            componentName = "Attribute Relationship";
            break;
        case 24:
            componentName = "Workflow / Flow";
            break;
        case 29:
            componentName = "Plugin Assembly";
            break;
        case 31:
            componentName = "SDK Message Processing Step";
            break;
        case 61:
            componentName = "Web Resource";
            break;
        case 62:
            componentName = "Site Map";
            break;
        case 80:
        case 90:
            componentName = componentTypeValue == 80 ? "Model-Driven App" : "Plugin Type";
            break;
        case 200:
            componentName = "Model-Driven App";
            break;
        case 300:
            componentName = "Canvas App";
            break;
        case 10088:
            componentName = "Connection Reference";
            break;
        default:
            componentName = $"Other / Custom Type ({componentTypeValue})";
            break;
    }

    Guid objectId = record.GetAttributeValue<Guid>("objectid");
    Console.WriteLine("-----------------------------------------");

    Console.ForegroundColor = ConsoleColor.DarkYellow;
    Console.WriteLine($"ComponentValue: {componentName} | Object ID: {objectId}");
    Console.ResetColor();

    // web resources
    if (componentTypeValue == 61)
    {
        totalChecked++;
        Entity webResources = client.Retrieve("webresource", objectId, new ColumnSet(true));

        string webRecName = webResources.GetAttributeValue<string>("name") ?? "None";
        string webRecDisplayName = webResources.GetAttributeValue<string>("displayname") ?? "None";
        string? rawWebRecDesc = webResources.GetAttributeValue<string>("description");

        if (string.IsNullOrWhiteSpace(rawWebRecDesc))
        {
            Reports.Add(new Report
            {
                Fix = "Add Web Resource Description",
                LogicalName = webRecName,
                Name = webRecDisplayName,
                ComponentValue = "Web Resource",
                Severity = Severity.Warning
            });

            totalIssues++;
        }
    }

    //canvas apps
    if (componentTypeValue == 300)
    {
        try
        {
            totalChecked++;
            Entity canvasAppMeta = client.Retrieve("canvasapp", objectId, new ColumnSet("name", "displayname", "description", "appversion"));

            string appName = canvasAppMeta.GetAttributeValue<string>("name") ?? "None";
            string appDisplayName = canvasAppMeta.GetAttributeValue<string>("displayname") ?? "None";

            string? rawAppDescription = canvasAppMeta.GetAttributeValue<string>("description");

            string appDescription = string.IsNullOrWhiteSpace(rawAppDescription) ? "None" : rawAppDescription;
            string appVersion = canvasAppMeta.GetAttributeValue<string>("appversion") ?? "None";

            if (string.IsNullOrWhiteSpace(rawAppDescription))
            {
                Reports.Add(new Report
                {
                    Name = appDisplayName,
                    LogicalName = appName,
                    ComponentValue = componentName,
                    Fix = "Canvas App needs a description.",
                    Severity = Severity.Warning
                });

                totalIssues++;
            }

            Console.WriteLine($"App Internal Name : {appName}");
            Console.WriteLine($"Display Name      : {appDisplayName}");
            Console.WriteLine($"Version           : {appVersion}");
            Console.WriteLine($"Description       : {appDescription}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error retrieving Canvas App record: {ex.Message}");
        }
    }

    //Model Driven App
    if (componentTypeValue == 80 || componentTypeValue == 200)
    {
        try
        {
            totalChecked++;
            Entity modelDrivenApp = client.Retrieve("appmodule", objectId, new ColumnSet(true));

            string? rawMdaDescription = modelDrivenApp.GetAttributeValue<string>("description");
            string mdaDescription = string.IsNullOrWhiteSpace(rawMdaDescription) ? "None" : rawMdaDescription;
            string mdaName = modelDrivenApp.GetAttributeValue<string>("name") ?? "None";
            string mdaLogicalName = modelDrivenApp.GetAttributeValue<string>("uniquename") ?? "None";

            Console.WriteLine($"MDA Logical Name: {mdaLogicalName}");
            Console.WriteLine($"Name:             {mdaName}");
            Console.WriteLine($"Description:      {mdaDescription}");

            if (string.IsNullOrWhiteSpace(rawMdaDescription))
            {
                Reports.Add(new Report
                {
                    Name = mdaName,
                    LogicalName = mdaLogicalName,
                    ComponentValue = componentName,
                    Fix = "Model-Driven App needs a description.",
                    Severity = Severity.Warning
                });

                totalIssues++;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }

    //Tables/entitiy
    if (componentTypeValue == 1)
    {
        bool needsReporting = false;

        try
        {
            totalChecked++;
            var entityRequest = new RetrieveEntityRequest
            {
                MetadataId = objectId,
                EntityFilters = EntityFilters.Entity | EntityFilters.Attributes
            };

            var entityResponse = (RetrieveEntityResponse)client.Execute(entityRequest);

            var entityMeta = entityResponse.EntityMetadata;

            string entityLogicalName = entityMeta.LogicalName;
            string entityDisplayName = entityMeta.DisplayName?.UserLocalizedLabel?.Label ?? "None";
            string? rawEntityDescription = entityMeta.Description?.UserLocalizedLabel?.Label;
            string entityDescription = string.IsNullOrWhiteSpace(rawEntityDescription) ? "None" : rawEntityDescription;

            var entityReport = new Report { ComponentValue = componentName, Name = entityDisplayName, LogicalName = entityLogicalName, Fix = "OK" };

            if (string.IsNullOrWhiteSpace(rawEntityDescription))
            {
                entityReport.Fix = "Table needs description.";
                needsReporting = true;

                totalIssues++;
            }

            Console.WriteLine($"Entity Logical Name : {entityLogicalName}");
            Console.WriteLine($"Display Name        : {entityDisplayName}");
            Console.WriteLine($"Description         : {entityDescription}");
            Console.WriteLine();
            Console.WriteLine("Custom Columns...");

            if (entityMeta.Attributes != null)
            {
                foreach (var attr in entityMeta.Attributes)
                {
                    if (attr.IsCustomAttribute.GetValueOrDefault(false))
                    {
                        totalChecked++;
                        string attrLogicalName = attr.LogicalName;
                        string attrDescription = attr.Description?.UserLocalizedLabel?.Label ?? string.Empty;

                        if (string.IsNullOrWhiteSpace(attrDescription))
                        {
                            Console.ForegroundColor = ConsoleColor.Red;
                            var columnReport = new Report { ComponentValue = "Column", Name = attrLogicalName, Fix = "Column needs description." };
                            entityReport.ColumnReport.Add(columnReport);
                            needsReporting = true;
                            totalIssues++;
                        }
                        else
                        {
                            Console.ForegroundColor = ConsoleColor.Green;
                        }

                        Console.WriteLine($"{attrLogicalName} - {attrDescription}");
                        Console.ResetColor();
                    }
                }
            }

            if (!string.IsNullOrWhiteSpace(rawEntityDescription) && entityReport.ColumnReport.Count > 0)
            {
                entityReport.Fix = "Table has missing column descriptions.";
            }

            // Add to main reports list only once if anything failed
            if (needsReporting)
            {
                Reports.Add(entityReport);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error retrieving entity metadata: {ex.Message}");
        }
    }

    //connection references
    if (componentTypeValue == 10088)
    {
        hasConnRef = true;
        try
        {
            var connQuery = new ColumnSet(
                "connectionreferencedisplayname",
                "connectionid",
                "connectionreferenceid",
                "connectionreferencelogicalname");

            Entity connRefMeta = client.Retrieve("connectionreference", objectId, connQuery);

            string connDisplayName = connRefMeta.GetAttributeValue<string>("connectionreferencedisplayname") ?? "None";
            string connectionid = connRefMeta.GetAttributeValue<string>("connectionid") ?? "None";
            Guid connectionreferenceid = connRefMeta.GetAttributeValue<Guid>("connectionreferenceid");
            string connectionreferencelogicalname = connRefMeta.GetAttributeValue<string>("connectionreferencelogicalname") ?? "None";

            Console.WriteLine($"Display Name                         : {connDisplayName}");
            Console.WriteLine($"Connection ID                        : {connectionid}");
            Console.WriteLine($"connectionreferenceid                : {connectionreferenceid}");
            Console.WriteLine($"connectionreferencelogicalname       : {connectionreferencelogicalname}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex}");
        }
    }
}


double gradePercent;
if (totalChecked > 0)
{
    gradePercent = ((double)(totalChecked - totalIssues) / totalChecked) * 100.0;
}
else 
{
    gradePercent = 100.0;
}


Console.WriteLine();
Console.WriteLine();
Console.ForegroundColor = ConsoleColor.DarkCyan;
Console.WriteLine("************************************************************");
Console.WriteLine($"Final Report: {totalIssues} out of {totalChecked} objects need corrections");
Console.WriteLine($"Grade: {gradePercent:F1}%");

if (hasConnRef)
{
    Console.WriteLine("This solution contains connection references.. ");
}

Console.WriteLine("************************************************************");
Console.ResetColor();

Console.WriteLine("------------------------------------");

string desktop = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
string filepath = Path.Combine(desktop, "WipperTEST.html");

StringBuilder htmlOutput = new StringBuilder();
//string enc(string? s) => WebUtility.HtmlEncode(s ?? "—");

htmlOutput.Append($$"""
    <head>
      <title>{{targetSolutionUniqueName}} Engineering Review</title>
      <style>
        body {
          font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
        }

        .header {
          color: darkslategrey;
          font-weight: bold;
          font-size: 26px;  
          line-height: 0;
        }

        .headerBody {
          color: darkslategrey;
          font-weight: bold;
          font-size: 18px;  
          padding-right: 12px;
        }

        .divCard {
          padding: 12px 15px;
          border: 1px solid rgba(47, 79, 79, 0.452);
        }

        .cardTopRow {
          display: flex;
          justify-content: space-between;
          align-items: center;
          margin-bottom: 4px;
        }

        .objName {
          font-weight: bold;
          font-size: 16px;
        }

        .objLogicalName {
          font-weight: lighter;
          color: rgb(81, 93, 104);
          font-size: 16px;
        }

        .objType {
          background-color: rgba(211, 211, 211, 0.582);
          font-weight: 600;
          font-size: 12px;
          padding: 4px 8px;
          text-transform: uppercase;
        }

        .objStatus {
          font-weight: 600;
          color: rgb(177, 38, 38);
          font-size: 15px;
          line-height: 1.4;
        }
      </style>
    </head>
    <body>

      <hr style="border: 2px solid darkslategrey;">
      <h1 class="header">Engineering Review</h1>

      <table>
        <tr><td class="headerBody">Name:</td><td>{{friendlyName}}</td></tr>
        <tr><td class="headerBody">LogicalName:</td><td>{{targetSolutionUniqueName}}</td></tr>
        <tr><td class="headerBody">Version:</td><td>{{version}}</td></tr>
        <tr><td class="headerBody">Description:</td><td>{{description}}</td></tr>
      </table>

      <hr style="border: 2px solid darkslategrey;">   
    """);

foreach (var item in Reports)
{
    htmlOutput.Append($$"""
        <div class="divCard">
          <div class="cardTopRow">
            <div>
              <span class="objName">{{item.Name}}</span> 
              <span class="objLogicalName">({{item.LogicalName}})</span>
            </div>
            <span class="objType">{{item.ComponentValue}}</span>
          </div>
          <div class="objStatus">{{item.Fix}}</div>
          <div class="objStatus">Severity: {{item.Severity.ToString()}}</div>
        </div>
        """);
}
htmlOutput.Append("</body></html>");


File.WriteAllText(filepath, htmlOutput.ToString(), Encoding.UTF8);

Console.WriteLine("Data can be located: " + filepath);



public class Report
{
    public string ComponentValue { get; set; } = string.Empty;
    public string Name { get; set; } = string.Empty;
    public string LogicalName { get; set; } = string.Empty;
    public string Fix { get; set; } = string.Empty;
    public Severity Severity { get; set; }
    public List<Report> ColumnReport { get; set; } = new List<Report>();
}


public enum Severity
{
    Error,
    Warning,
    Info

}
