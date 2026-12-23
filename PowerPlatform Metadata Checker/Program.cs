using Microsoft.Identity.Client;
using Microsoft.PowerPlatform.Dataverse.Client;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Messages;
using Microsoft.Xrm.Sdk.Metadata;
using Microsoft.Xrm.Sdk.Query;
using System.Net;
using System.Text;





//var connectionString =
//    "AuthType=ClientSecret;" +
//    $"Url={Environment.GetEnvironmentVariable("EnvironmentURL")};" +
//    $"ClientId={Environment.GetEnvironmentVariable("ClientId")};" +
//    $"ClientSecret={Environment.GetEnvironmentVariable("ClientSecret")}";


//using var client = new ServiceClient(connectionString);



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


bool closeApp = false;

while (!closeApp)
{
    Console.Write("Solution Logical Name: ");

    string targetSolutionUniqueName = (Console.ReadLine() ?? string.Empty).Trim().ToLower();


    int totalChecked = 0;
    int totalIssues = 0;
    int totalColumnIssues = 0;
    bool tableNeedsDescription = false;

    //check for connection ref in solution
    bool hasConnRef = false;

    //check if connection is successful
    if (!client.IsReady)
        throw new Exception(client.LastError);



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

    //checking if object is the base layer.
    var layerQuery = new QueryExpression("msdyn_componentlayer")
    {
        ColumnSet = new ColumnSet("msdyn_componentid", "msdyn_solutionname", "msdyn_order")
    };
    

    var baseSolutionByComponent = new Dictionary<string, string>();
    try
    {
        var layerRows = client.RetrieveMultiple(layerQuery);
        foreach (var row in layerRows.Entities)
        {
            var compId = row.GetAttributeValue<string>("msdyn_componentid");
            var solName = row.GetAttributeValue<string>("msdyn_solutionname") ?? "Unknown";
            if (!string.IsNullOrWhiteSpace(compId))
                baseSolutionByComponent[compId] = solName;


            Console.WriteLine(compId + solName);


        }
       
    }
    catch (Exception ex)
    {
        Console.WriteLine($"Layer lookup skipped: {ex.Message}");
    }
 

    // thinking about adding missing dependencies
    /*
    var reqDep = new RetrieveMissingDependenciesRequest 
    {
        SolutionUniqueName = targetSolutionUniqueName
    };
    var reqDepResponse = (RetrieveMissingDependenciesResponse)client.Execute(reqDep);

    var solutionNames = new Dictionary<Guid, string>
    {
        [Guid.Parse("fd140aae-4df4-11dd-bd17-0019b9312238")] = "Active"
    };

    var solutionRows = client.RetrieveMultiple(new QueryExpression("solution")
    {
        ColumnSet = new ColumnSet("solutionid", "uniquename", "friendlyname")
    });

    foreach (var item in solutionRows.Entities)
    {
        var friendly = item.GetAttributeValue<string>("friendlyname");
        var unique = item.GetAttributeValue<string>("uniquename");

        solutionNames[item.Id] = !string.IsNullOrWhiteSpace(friendly)
            ? friendly
            : !string.IsNullOrWhiteSpace(unique)
                ? unique
                : item.Id.ToString();
    }
    foreach (var item in solutionNames)
    {
        Console.WriteLine($"{item.Key} | {item.Value}");
    }
    */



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
            case 20:
                componentName = "Security Role";
                break;
            case 24:
                componentName = "Workflow / Flow";
                break;
            case 29:
                componentName = "Workflow / Flow";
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
            case 91:
                componentName = "Plugin Assembly";
                break;
            case 92:
                componentName = "SDK Message Processing Step";
                break;
            case 200:
                componentName = "Model-Driven App";
                break;
            case 300:
                componentName = "Canvas App";
                break;
            case 380:
                componentName = "Environment Variable Definition";
                break;
            case 381:
                componentName = "Environment Variable Value";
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
            Entity webResources = client.Retrieve("webresource", objectId, new ColumnSet("name", "displayname", "description"));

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

                ////totalIssues++;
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

                    //totalIssues++;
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
                Entity modelDrivenApp = client.Retrieve("appmodule", objectId, new ColumnSet("description","name","uniquename"));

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

                    //totalIssues++;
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


                var entityReport = new Report { ComponentValue = componentName, Name = entityDisplayName, Fix = "OK", LogicalName = entityLogicalName, Severity = Severity.Info };

                if (string.IsNullOrWhiteSpace(rawEntityDescription))
                {
                    entityReport.Fix = "Table needs description.";
                    needsReporting = true;
                    entityReport.Severity = Severity.Warning;
                    tableNeedsDescription = true;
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

                                var columnReport = new Report { ComponentValue = "Column", Name = attrLogicalName, Fix = "Column needs description.", Severity = Severity.Warning };
                                entityReport.ColumnReport.Add(columnReport);
                                needsReporting = true;
                                //totalIssues++;
                                totalColumnIssues++;

                                entityReport.Severity = Severity.Warning;

                                if (tableNeedsDescription)
                                {
                                    entityReport.Fix = "Table/Column has missing descriptions.";
                                }
                                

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

        //environment variable definitions
        if (componentTypeValue == 380)
        {
            try
            {
                totalChecked++;
                Entity envVarDef = client.Retrieve("environmentvariabledefinition", objectId, new ColumnSet("schemaname", "displayname", "description", "defaultvalue"));

                string schemaName = envVarDef.GetAttributeValue<string>("schemaname") ?? "None";
                string envDisplayName = envVarDef.GetAttributeValue<string>("displayname") ?? "None";
                string? rawEnvDesc = envVarDef.GetAttributeValue<string>("description");
                string defaultValue = envVarDef.GetAttributeValue<string>("defaultvalue") ?? "None";

                Console.WriteLine($"Schema Name  : {schemaName}");
                Console.WriteLine($"Display Name : {envDisplayName}");
                Console.WriteLine($"Description  : {(string.IsNullOrWhiteSpace(rawEnvDesc) ? "None" : rawEnvDesc)}");
                Console.WriteLine($"Default Value: {defaultValue}");

                if (string.IsNullOrWhiteSpace(rawEnvDesc))
                {
                    Reports.Add(new Report
                    {
                        Name = envDisplayName,
                        LogicalName = schemaName,
                        ComponentValue = componentName,
                        Fix = "Environment Variable Definition needs a description.",
                        Severity = Severity.Error
                    });

                    //totalIssues++;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error retrieving Environment Variable Definition: {ex.Message}");
            }
        }

        //environment variable values
        if (componentTypeValue == 381)
        {
            try
            {
                Entity envVarVal = client.Retrieve("environmentvariablevalue", objectId, new ColumnSet("value", "environmentvariabledefinitionid"));

                string valText = envVarVal.GetAttributeValue<string>("value") ?? "None";
                var defRef = envVarVal.GetAttributeValue<EntityReference>("environmentvariabledefinitionid");

                Console.WriteLine($"Value        : {valText}");
                Console.WriteLine($"Definition ID: {defRef?.Id.ToString() ?? "None"}");

                Reports.Add(new Report
                {
                    Name = defRef?.Name ?? objectId.ToString(),
                    LogicalName = objectId.ToString(),
                    ComponentValue = componentName,
                    Fix = "Environment Variable Value included in solution; verify target environment value.",
                    Severity = Severity.Info
                });
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error retrieving Environment Variable Value: {ex.Message}");
            }
        }

        //workflows / cloud flows
        if (componentTypeValue == 29)
        {
            try
            {
                totalChecked++;
                Entity workflowMeta = client.Retrieve("workflow", objectId, new ColumnSet("name", "uniquename", "description"));

                string wfName = workflowMeta.GetAttributeValue<string>("name") ?? "None";
                string wfUniqueName = workflowMeta.GetAttributeValue<string>("uniquename") ?? "None";
                string? rawWfDesc = workflowMeta.GetAttributeValue<string>("description");

                Console.WriteLine($"Workflow Name  : {wfName}");
                Console.WriteLine($"Unique Name    : {wfUniqueName}");
                Console.WriteLine($"Description    : {(string.IsNullOrWhiteSpace(rawWfDesc) ? "None" : rawWfDesc)}");

                if (string.IsNullOrWhiteSpace(rawWfDesc))
                {
                    Reports.Add(new Report
                    {
                        Name = wfName,
                        LogicalName = wfUniqueName,
                        ComponentValue = componentName,
                        Fix = "Workflow / Flow needs a description.",
                        Severity = Severity.Warning
                    });

                    //totalIssues++;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error retrieving Workflow / Flow: {ex.Message}");
            }
        }

        //security roles
        if (componentTypeValue == 20)
        {
            try
            {
                totalChecked++;
                Entity roleMeta = client.Retrieve("role", objectId, new ColumnSet("name", "description"));

                string roleName = roleMeta.GetAttributeValue<string>("name") ?? "None";
                string? rawRoleDesc = roleMeta.GetAttributeValue<string>("description");

                Console.WriteLine($"Role Name  : {roleName}");
                Console.WriteLine($"Description: {(string.IsNullOrWhiteSpace(rawRoleDesc) ? "None" : rawRoleDesc)}");

                if (string.IsNullOrWhiteSpace(rawRoleDesc))
                {
                    Reports.Add(new Report
                    {
                        Name = roleName,
                        LogicalName = roleName,
                        ComponentValue = componentName,
                        Fix = "Security Role needs a description.",
                        Severity = Severity.Warning
                    });

                    //totalIssues++;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error retrieving Security Role: {ex.Message}");
            }
        }

        //plugin assemblies
        if (componentTypeValue == 91)
        {
            try
            {
                totalChecked++;
                Entity assemblyMeta = client.Retrieve("pluginassembly", objectId, new ColumnSet("name", "description"));

                string asmName = assemblyMeta.GetAttributeValue<string>("name") ?? "None";
                string? rawAsmDesc = assemblyMeta.GetAttributeValue<string>("description");

                Console.WriteLine($"Assembly Name: {asmName}");
                Console.WriteLine($"Description  : {(string.IsNullOrWhiteSpace(rawAsmDesc) ? "None" : rawAsmDesc)}");

                if (string.IsNullOrWhiteSpace(rawAsmDesc))
                {
                    Reports.Add(new Report
                    {
                        Name = asmName,
                        LogicalName = asmName,
                        ComponentValue = componentName,
                        Fix = "Plugin Assembly needs a description.",
                        Severity = Severity.Warning
                    });

                    //totalIssues++;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error retrieving Plugin Assembly: {ex.Message}");
            }
        }

        //sdk message processing steps
        if (componentTypeValue == 92 || componentTypeValue == 31)
        {
            try
            {
                totalChecked++;
                Entity stepMeta = client.Retrieve("sdkmessageprocessingstep", objectId, new ColumnSet("name", "description"));

                string stepName = stepMeta.GetAttributeValue<string>("name") ?? "None";
                string? rawStepDesc = stepMeta.GetAttributeValue<string>("description");

                Console.WriteLine($"Step Name  : {stepName}");
                Console.WriteLine($"Description: {(string.IsNullOrWhiteSpace(rawStepDesc) ? "None" : rawStepDesc)}");

                if (string.IsNullOrWhiteSpace(rawStepDesc))
                {
                    Reports.Add(new Report
                    {
                        Name = stepName,
                        LogicalName = stepName,
                        ComponentValue = componentName,
                        Fix = "SDK Message Processing Step needs a description.",
                        Severity = Severity.Error
                    });

                    //totalIssues++;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error retrieving SDK Message Processing Step: {ex.Message}");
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

                if (!string.IsNullOrWhiteSpace(connectionid))
                {
                    totalChecked++;
                    Reports.Add(new Report
                    {
                        Name = connDisplayName,
                        LogicalName = connectionreferencelogicalname,
                        ComponentValue = componentName,
                        Fix = "No fix required — bound connection reference detected.",
                        Severity = Severity.Info
                    });

                   // //totalIssues++;
                }
                else
                {
                    Reports.Add(new Report
                    {
                        Name = connDisplayName,
                        LogicalName = connectionreferencelogicalname,
                        ComponentValue = componentName,
                        Fix = "Connection Reference present in solution.",
                        Severity = Severity.Info
                    });
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex}");
            }
        }
    }


    /// count parent issues
    int parentIssues = Reports.Count(r => r.Severity != Severity.Info);

    // Count child/  column issues
    int columnIssues = Reports.Sum(r => r.ColumnReport.Count(c => c.Severity != Severity.Info));

    //sum them
    totalIssues = parentIssues + columnIssues;


    double gradePercent;
    if (totalChecked > 0)
    {
        gradePercent = Math.Max(0.0, ((double)(totalChecked - totalIssues) / totalChecked) * 100.0);
    }
    else
    {
        gradePercent = 100.0;
    }

    // counts of other metrics
    int errorCount = Reports.Count(r => r.Severity == Severity.Error)
        + Reports.Sum(r => r.ColumnReport.Count(c => c.Severity == Severity.Error));

    int warningCount = Reports.Count(r => r.Severity == Severity.Warning)
                     + Reports.Sum(r => r.ColumnReport.Count(c => c.Severity == Severity.Warning));

    int infoCount = Reports.Count(r => r.Severity == Severity.Info)
        + Reports.Sum(r => r.ColumnReport.Count(c => c.Severity == Severity.Info));

    
    totalColumnIssues = columnIssues;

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
    string filepath = Path.Combine(desktop, $"{targetSolutionUniqueName}-EngineeringReview.html");

    var orderedReport = Reports.OrderBy(x => x.Severity);

    StringBuilder htmlOutput = new StringBuilder();
    
    
    string enc(string? s) => WebUtility.HtmlEncode(s ?? "—");

    htmlOutput.Append($$"""
    <head>
      <title>{{enc(targetSolutionUniqueName)}} Engineering Review</title>
      <style>
      body {
        font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
        color: #1f2937;
        background: #e5e7eb;
        margin: 0;
        padding: 20px 0;
      }

      .reportContainer {
        max-width: 900px;
        margin: 0 auto;
        background: #ffffff;
        padding: 24px 28px;
        border-radius: 4px;
        box-shadow: 0 1px 4px rgba(0, 0, 0, 0.08);
      }

      .reportTitle {
        margin: 0 0 14px 0;
        padding-bottom: 10px;
        border-bottom: 1px solid #cbd5e1;
        color: #1e293b;
        display: flex;
        justify-content: space-between;
        font-size: 24px;
        font-weight: 700;
      }

      .summaryTable {
        border-collapse: collapse;
        margin-bottom: 14px;
        font-size: 14px;
      }

      .summaryTable td {
        padding: 3px 14px 3px 0;
        vertical-align: top;
      }

      .summaryTableLabel {
        color: #4b5563;
        font-weight: 600;
      }

      .summaryTableValue {
        color: #111827;
        font-weight: 600;
      }

      .summaryBar {
        display: flex;
        gap: 18px;
        padding: 8px 12px;
        margin-bottom: 16px;
        background: #f8fafc;
        border: 1px solid #e2e8f0;
        border-radius: 3px;
        font-size: 13px;
        font-weight: 600;
      }

      .sumError { color: #dc2626; }
      .sumWarn  { color: #b45309; }
      .sumInfo  { color: #111827; }
      .sumMeta  { color: #4b5563; margin-left: auto; font-weight: 500; }

      .divCard {
        padding: 11px 14px;
        margin-bottom: 10px;
        border: 1px solid #d1d5db;
        border-radius: 3px;
        background: #ffffff;
      }

      .cardTopRow {
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-bottom: 4px;
      }

      .objName {
        font-weight: 700;
        font-size: 15px;
        color: #111827;
      }

      .objLogicalName {
        font-weight: 400;
        color: #6b7280;
        font-size: 14px;
      }

      .objType {
        background-color: #f1f5f9;
        color: #334155;
        font-weight: 600;
        font-size: 11px;
        padding: 3px 7px;
        border-radius: 2px;
        text-transform: uppercase;
        letter-spacing: 0.02em;
      }

      .objStatus {
        font-weight: 600;
        font-size: 14px;
        line-height: 1.4;
      }

      .columnTable {
        width: 100%;
        table-layout: fixed;
        border-collapse: collapse;
        margin-top: 10px;
        font-size: 13px;
      }

      .columnTable thead {
        background-color: #f8fafc;
      }

      .columnTable th {
        font-weight: 600;
        color: #1f2937;
        text-align: left;
        padding: 6px 8px;
        border-bottom: 1px solid #dc2626;
      }

      .columnTable td {
        text-align: left;
        padding: 6px 8px;
        border-bottom: 1px solid #e5e7eb;
      }

      .columnTable tbody tr:last-child td {
        border-bottom: none;
      }

      .endingSummary {
        text-align: center;
      }
    </style>
    </head>
    <body>
      <div class="reportContainer">
        <h1 class="reportTitle">Engineering Review<span >Grade: {{gradePercent:F1}}%</span></h1>

        <table class="summaryTable">
          <tr><td class="summaryTableLabel">Name:</td><td class="summaryTableValue">{{enc(friendlyName)}}</td></tr>
          <tr><td class="summaryTableLabel">Logical Name:</td><td class="summaryTableValue">{{enc(targetSolutionUniqueName)}}</td></tr>
          <tr><td class="summaryTableLabel">Version:</td><td class="summaryTableValue">{{version}}</td></tr>
          <tr><td class="summaryTableLabel">Description:</td><td class="summaryTableValue">{{enc(description)}}</td></tr>
        </table>

        <div class="summaryBar">
          <span class="sumError">{{errorCount}} Error(s)</span>
          <span class="sumWarn">{{warningCount}} Warning(s)</span>
          <span class="sumInfo">{{infoCount}} Info(s)</span>

          <span class="sumMeta">{{Reports.Count() + Reports.Sum(r => r.ColumnReport.Count())}} Finding(s)</span>
        </div>

      <hr style="border: 1px solid #cbd5e1;">   
    """);

    string severityColor;

    foreach (var item in orderedReport)
    {
        switch (item.Severity)
        {
            case Severity.Error:
                severityColor = "#dc2626";
                break;
            case Severity.Info:
                severityColor = "#111827";
                break;
            case Severity.Warning:
                severityColor = "#b45309";
                break;
            default:
                severityColor = "#b45309";
                break;
        }

        htmlOutput.Append($$"""
        <div class="divCard" style="border-left: 1px solid {{severityColor}};">
          <div class="cardTopRow">
            <div>
              <span class="objName">{{enc(item.Name)}}</span> 
              <span class="objLogicalName">({{enc(item.LogicalName)}})</span>
            </div>
            <span class="objType">{{item.ComponentValue}}</span>
          </div>
          <div class="objStatus" style="color: {{severityColor}};">{{item.Fix}}</div>
          <div class="objStatus" style="color: {{severityColor}};">Severity: {{item.Severity.ToString()}}</div>
        <div style="margin-bottom: 4px;">
        </div>
        """);

        if (item.ColumnReport.Count > 0)
        {
            htmlOutput.Append($"""
                        <table class="columnTable">
              <thead >
                <tr>
                  <th style="border-bottom: 1px solid {severityColor};">Column</th>
                  <th style="border-bottom: 1px solid {severityColor};">Action Required</th>
                </tr>
              </thead>
              <tbody>
            """);

            foreach (var column in item.ColumnReport)
            {
                htmlOutput.Append($"""
                <tr>
                  <td>{enc(column.Name)}</td>
                  <td class="actionText" style="color: {severityColor};">{column.Fix}</td>
                </tr>
            """);
            }
            htmlOutput.Append($"""
              </tbody>
            </table>
            """);
        }

        htmlOutput.Append("""
    </div>
    <hr style="border: 0px;">
    """);
    }
    htmlOutput.Append("""
    <p class="endingSummary">Summary</p>
    """);
    htmlOutput.Append($"""
    <p class="endingSummary"><span style="font-weight: bold;">{totalIssues}</span> out of <span style="font-weight: bold;">{totalChecked}</span> objects flagged for correction.</p>
    """);

    if (errorCount == 0 && warningCount == 0)
    {
        htmlOutput.Append($"""
    <p class="endingSummary">All checked components met documentation and ALM standards ({gradePercent:F1}%).</p>
    """);
    }
    else if (errorCount == 0 && warningCount > 0)
    {
        htmlOutput.Append($"""
    <p class="endingSummary">Passed with {warningCount} warning(s) to address for documentation/maintainability ({gradePercent:F1}%).</p>
    """);
    }
    else if (errorCount > 0)
    {
        htmlOutput.Append($"""
    <p class="endingSummary">Action required: {errorCount} error(s) and {warningCount} warning(s) flagged ({gradePercent:F1}%).</p>
    """);
    }

    htmlOutput.Append("</div></body></html>");

    File.WriteAllText(filepath, htmlOutput.ToString(), Encoding.UTF8);

    Console.WriteLine("Data can be located: " + filepath);

    Console.WriteLine($"\n\n");
    Console.WriteLine("Do you want to check another solution? (y/n)");
    string response = Console.ReadLine().ToLower().Trim();

    if (response != "y" || string.IsNullOrWhiteSpace(response))
    {
        closeApp = true;
        Console.WriteLine("Closing.\n");
    }
    else
    {
        Console.WriteLine();
        Console.Clear();
    }
 
}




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