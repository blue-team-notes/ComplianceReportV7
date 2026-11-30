// Sample File
let
    Source = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Lowercased Text" = Table.TransformColumns(Source,{{"Name", Text.Lower, type text}}),
    #"Filtered Rows" = Table.SelectRows(#"Lowercased Text", each Text.EndsWith([Name], "computers.csv")),
    Navigation1 = #"Filtered Rows"{0}[Content]
in
    Navigation1

// Parameter1
#"Sample File" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File
let
    Source = Csv.Document(Parameter1,[Delimiter=",", Columns=8, Encoding=1252, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers"

// Transform File
let
    Source = (Parameter1 as binary) => let
    Source = Csv.Document(Parameter1,[Delimiter=",", Columns=8, Encoding=1252, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers"
in
    Source

// Parameter7
#"Sample File (7)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (7)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (7)
let
    Source = Excel.Workbook(Parameter7, null, true),
    Sheet1_Sheet = Source{[Item="Sheet1",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Sheet1_Sheet, [PromoteAllScalars=true])
in
    #"Promoted Headers"

// Sample File (7)
let
    Query1 = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Lowercased Text" = Table.TransformColumns(Query1,{{"Name", Text.Lower, type text}}),
    #"Filtered Rows" = Table.SelectRows(#"Lowercased Text", each ([Name] = "w10buildsupport.xlsx")),
    Navigation1 = #"Filtered Rows"{0}[Content]
in
    Navigation1

// Transform File (7)
let
    Source = (Parameter7 as binary) => let
    Source = Excel.Workbook(Parameter7, null, true),
    Sheet1_Sheet = Source{[Item="Sheet1",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Sheet1_Sheet, [PromoteAllScalars=true])
in
    #"Promoted Headers"
in
    Source

// Parameter8
#"Sample File (8)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (8)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (8)
let
    Source = Excel.Workbook(Parameter8, null, true),
    Sheet1_Sheet = Source{[Item="Sheet1",Kind="Sheet"]}[Data]
in
    Sheet1_Sheet

// Sample File (8)
let
    Query1 = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Lowercased Text" = Table.TransformColumns(Query1,{{"Name", Text.Lower, type text}}),
    #"Filtered Rows" = Table.SelectRows(#"Lowercased Text", each [Name] = "exclusions.xlsx"),
    Navigation1 = #"Filtered Rows"{0}[Content]
in
    Navigation1

// Transform File (8)
let
    Source = (Parameter8 as binary) => let
    Source = Excel.Workbook(Parameter8, null, true),
    Sheet1_Sheet = Source{[Item="Sheet1",Kind="Sheet"]}[Data]
in
    Sheet1_Sheet
in
    Source

// Sample File (9)
let
    Query1 = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Lowercased Text" = Table.TransformColumns(Query1,{{"Name", Text.Lower, type text}}),
    #"Filtered Rows" = Table.SelectRows(#"Lowercased Text", each ([Name] = "grafton_da.csv" or [Name] = "ikh_da.csv" or [Name] = "iseroda.csv" or [Name] = "leylandda.csv" or [Name] = "polvo_da.csv" or [Name] = "se_da.csv")),
    Navigation1 = #"Filtered Rows"{0}[Content]
in
    Navigation1

// Parameter9
#"Sample File (9)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (9)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (9)
let
    Source = Csv.Document(Parameter9,[Delimiter=",", Columns=5, Encoding=1252, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers"

// Transform File (9)
let
    Source = (Parameter9 as binary) => let
    Source = Csv.Document(Parameter9,[Delimiter=",", Columns=5, Encoding=1252, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers"
in
    Source

// Sample File (10)
let
    Query1 = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Query1, each ([Name] = "FileToDataTypeMapping.csv")),
    Navigation1 = #"Filtered Rows"{0}[Content]
in
    Navigation1

// Parameter10
#"Sample File (10)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (10)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (10)
let
    Source = Csv.Document(Parameter10,[Delimiter=",", Columns=3, Encoding=65001, QuoteStyle=QuoteStyle.None])
in
    Source

// Transform File (10)
let
    Source = (Parameter10 as binary) => let
    Source = Csv.Document(Parameter10,[Delimiter=",", Columns=3, Encoding=65001, QuoteStyle=QuoteStyle.None])
in
    Source
in
    Source

// Sample File (11)
let
    Query1 = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Query1, each ([Name] = "ad_scanner_smb_GMGB.graftonplc.net.txt" or [Name] = "ad_scanner_smb_gmni.graftonplc.net.txt" or [Name] = "ad_scanner_smb_gmroi.graftonplc.net.txt" or [Name] = "ad_scanner_smb_grafman.graftonplc.net.txt" or [Name] = "ad_scanner_smb_graftonho.graftonplc.net.txt" or [Name] = "ad_scanner_smb_graftonplc.net.txt" or [Name] = "ad_scanner_smb_hq.leylandsdm.co.uk.txt" or [Name] = "ad_scanner_smb_ikh.local.txt" or [Name] = "ad_scanner_smb_inhouse.graftonplc.net.txt" or [Name] = "ad_scanner_smb_mfp.graftonplc.net.txt" or [Name] = "ad_scanner_smb_POLVO.loc.txt" or [Name] = "ad_scanner_smb_salvadorescoda.com.txt" or [Name] = "ad_scanner_smb_selco.graftonplc.net.txt" or [Name] = "ad_scanner_smb_woerden.local.txt" or [Name] = "ad_scanner_smb_woodies.graftonplc.net.txt")),
    Navigation1 = #"Filtered Rows"{0}[Content]
in
    Navigation1

// Parameter11
#"Sample File (11)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (11)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (11)
let
    Source = Csv.Document(Parameter11,[Delimiter="	", Columns=10, Encoding=1252, QuoteStyle=QuoteStyle.None])
in
    Source

// Transform File (11)
let
    Source = (Parameter11 as binary) => let
    Source = Csv.Document(Parameter11,[Delimiter="	", Columns=10, Encoding=1252, QuoteStyle=QuoteStyle.None])
in
    Source
in
    Source

// Parameter12
#"Sample File (12)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (12)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (12)
let
    Source = Excel.Workbook(Parameter12, null, true),
    Sheet1_Sheet = Source{[Item="Sheet1",Kind="Sheet"]}[Data]
in
    Sheet1_Sheet

// Sample File (12)
let
    Query1 = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Query1, each ([Name] = "XDR_Approved_Versions.xlsx")),
    Navigation1 = #"Filtered Rows"{0}[Content]
in
    Navigation1

// Transform File (12)
let
    Source = (Parameter12 as binary) => let
    Source = Excel.Workbook(Parameter12, null, true),
    Sheet1_Sheet = Source{[Item="Sheet1",Kind="Sheet"]}[Data]
in
    Sheet1_Sheet
in
    Source

// Sample File (14)
let
    Query1 = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Query1, each ([Name] = "Intune.csv")),
    Navigation1 = #"Filtered Rows"{0}[Content]
in
    Navigation1

// Parameter14
#"Sample File (14)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (14)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (14)
let
    Source = Csv.Document(Parameter14,[Delimiter=",", Columns=53, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers"

// Transform File (14)
let
    Source = (Parameter14 as binary) => let
    Source = Csv.Document(Parameter14,[Delimiter=",", Columns=53, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers"
in
    Source

// Parameter15
#"Sample File (15)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (15)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (15)
let
    Source = Excel.Workbook(Parameter15, null, true),
    Sheet1_Sheet = Source{[Item="Sheet1",Kind="Sheet"]}[Data]
in
    Sheet1_Sheet

// Sample File (15)
let
    Source = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "MailDomainByBU.xlsx")),
    Navigation1 = #"Filtered Rows"{0}[Content]
in
    Navigation1

// Transform File (15)
let
    Source = (Parameter15 as binary) => let
    Source = Excel.Workbook(Parameter15, null, true),
    Sheet1_Sheet = Source{[Item="Sheet1",Kind="Sheet"]}[Data]
in
    Sheet1_Sheet
in
    Source

// Sample File (16)
let
    Query1 = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Query1, each ([Name] = "SelcoExclusions_v7.csv")),
    Navigation1 = #"Filtered Rows"{0}[Content]
in
    Navigation1

// Parameter16
#"Sample File (16)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (16)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (16)
let
    Source = Table.FromColumns({Lines.FromBinary(Parameter16, null, null, 1252)})
in
    Source

// Transform File (16)
let
    Source = (Parameter16 as binary) => let
    Source = Table.FromColumns({Lines.FromBinary(Parameter16, null, null, 1252)})
in
    Source
in
    Source

// Sample File (17)
let
    Source = SP_V7_Files,
  #"Filtered rows 1" = Table.SelectRows(Source, each ([Name] = "Host Insights - System Information_v7.csv")),
    Navigation1 = #"Filtered rows 1"{0}[Content]
in
    Navigation1

// Parameter17
#"Sample File (17)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (17)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (17)
let
    Source = Csv.Document(Parameter17,[Delimiter="	", Columns=25, Encoding=1252, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers"

// Transform File (17)
let
    Source = (Parameter17 as binary) =>
        let
            CsvSource = Csv.Document(
                Parameter17,
                [
                    Delimiter = ",",
                    Encoding = 1252,
                    QuoteStyle = QuoteStyle.Csv
                ]
            ),
            #"Promoted Headers" = Table.PromoteHeaders(
                CsvSource,
                [PromoteAllScalars = true]
            )
        in
            #"Promoted Headers"
in
    Source

// Sample File (18)
let
    Source = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "workloader-wkld-export.csv")),
    Navigation1 = #"Filtered Rows"{0}[Content]
in
    Navigation1

// Parameter18
#"Sample File (18)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (18)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (18)
let
    Source = Csv.Document(Parameter18,[Delimiter=",", Columns=45, Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers"

// Transform File (18)
let
    Source = (Parameter18 as binary) => let
    Source = Csv.Document(Parameter18,[Delimiter=",", Columns=45, Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers"
in
    Source

// Sample File (19)
let
    Source = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "XDR Column Map.csv")),
    Navigation1 = #"Filtered Rows"{0}[Content]
in
    Navigation1

// Parameter19
#"Sample File (19)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (19)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (19)
let
    Source = Csv.Document(Parameter19,[Delimiter=",", Columns=2, Encoding=65001, QuoteStyle=QuoteStyle.None])
in
    Source

// Transform File (19)
let
    Source = (Parameter19 as binary) => let
    Source = Csv.Document(Parameter19,[Delimiter=",", Columns=2, Encoding=65001, QuoteStyle=QuoteStyle.None])
in
    Source
in
    Source

// Sample File (21)
let
    Source = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "agents.json")),
    Navigation1 = #"Filtered Rows"{0}[Content]
in
    Navigation1

// Parameter21
#"Sample File (21)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (21)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (21)
let
    Source = Json.Document(Parameter21),
    #"Converted to Table" = Table.FromRecords({Source}),
    #"Expanded pagination" = Table.ExpandRecordColumn(#"Converted to Table", "pagination", {"total", "limit", "offset", "sort"}, {"pagination.total", "pagination.limit", "pagination.offset", "pagination.sort"}),
    #"Changed Type" = Table.TransformColumnTypes(#"Expanded pagination",{{"agents", type any}, {"pagination.total", Int64.Type}, {"pagination.limit", Int64.Type}, {"pagination.offset", Int64.Type}, {"pagination.sort", type any}})
in
    #"Changed Type"

// Transform File (21)
let
    Source = (Parameter21 as binary) => let
    Source = Json.Document(Parameter21),
    #"Converted to Table" = Table.FromRecords({Source}),
    #"Expanded pagination" = Table.ExpandRecordColumn(#"Converted to Table", "pagination", {"total", "limit", "offset", "sort"}, {"pagination.total", "pagination.limit", "pagination.offset", "pagination.sort"}),
    #"Changed Type" = Table.TransformColumnTypes(#"Expanded pagination",{{"agents", type any}, {"pagination.total", Int64.Type}, {"pagination.limit", Int64.Type}, {"pagination.offset", Int64.Type}, {"pagination.sort", type any}})
in
    #"Changed Type"
in
    Source

// Sample File (22)
let
    Source = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "EntraJoined.csv")),
    Navigation1 = #"Filtered Rows"{0}[Content]
in
    Navigation1

// Parameter22
#"Sample File (22)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (22)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (22)
let
    Source = Csv.Document(Parameter22,[Delimiter=",", Columns=9, Encoding=1252, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers"

// Transform File (22)
let
    Source = (Parameter22 as binary) => let
    Source = Csv.Document(Parameter22,[Delimiter=",", Columns=9, Encoding=1252, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers"
in
    Source

// Sample File (23)
let
    Source = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "XDR Endpoint Details.csv")),
    Navigation1 = #"Filtered Rows"{0}[Content]
in
    Navigation1

// Parameter23
#"Sample File (23)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (23)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (23)
let
    Source = Csv.Document(Parameter23,[Delimiter=",", Columns=76, Encoding=1252, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers"

// Transform File (23)
let
    Source = (Parameter23 as binary) => let
    Source = Csv.Document(Parameter23,[Delimiter=",", Columns=76, Encoding=1252, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers"
in
    Source

// Sample File (24)
let
    Source = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "IKH_Users.csv" or [Name] = "IseroUsers.csv" or [Name] = "LeylandUsers.csv" or [Name] = "Polvo_Users.csv" or [Name] = "SE_Users.csv" or [Name] = "users_GMGB.graftonplc.net.csv" or [Name] = "users_gmni.graftonplc.net.csv" or [Name] = "users_gmroi.graftonplc.net.csv" or [Name] = "users_grafman.graftonplc.net.csv" or [Name] = "users_graftonho.graftonplc.net.csv" or [Name] = "users_graftonplc.net.csv" or [Name] = "users_inhouse.graftonplc.net.csv" or [Name] = "users_mfp.graftonplc.net.csv" or [Name] = "users_selco.graftonplc.net.csv" or [Name] = "users_woodies.graftonplc.net.csv")),
    #"Filtered Hidden Files1" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    Navigation1 = #"Filtered Hidden Files1"{0}[Content]
in
    Navigation1

// Parameter24
#"Sample File (24)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (24)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (24)
let
    Source = Csv.Document(Parameter24,[Delimiter=",", Columns=14, Encoding=1252, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers"

// Transform File (24)
let
    Source = (Parameter24 as binary) => let
    Source = Csv.Document(Parameter24,[Delimiter=",", Columns=14, Encoding=1252, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers"
in
    Source

// Sample File (2)
let
    Source = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "agents.json")),
    #"Filtered Hidden Files1" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    Navigation1 = #"Filtered Hidden Files1"{0}[Content]
in
    Navigation1

// Parameter2
#"Sample File (2)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (2)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (2)
let
    Source = Json.Document(Parameter2),
    #"Converted to Table" = Table.FromList(Source, Splitter.SplitByNothing(), null, null, ExtraValues.Error),
    #"Expanded Column1" = Table.ExpandRecordColumn(#"Converted to Table", "Column1", {"id", "uuid", "name", "platform", "distro", "ip", "last_scanned", "plugin_feed_id", "core_build", "core_version", "linked_on", "last_connect", "status", "groups", "supports_remote_logs", "network_uuid", "network_name", "profile_uuid", "profile_name", "supports_remote_settings", "asset_uuid", "health", "health_state_name", "safe_mode", "last_safe_mode", "fredi_status", "runtime_scanning_health", "nessus_scanning_health"}, {"id", "uuid", "name", "platform", "distro", "ip", "last_scanned", "plugin_feed_id", "core_build", "core_version", "linked_on", "last_connect", "status", "groups", "supports_remote_logs", "network_uuid", "network_name", "profile_uuid", "profile_name", "supports_remote_settings", "asset_uuid", "health", "health_state_name", "safe_mode", "last_safe_mode", "fredi_status", "runtime_scanning_health", "nessus_scanning_health"}),
    #"Changed Type" = Table.TransformColumnTypes(#"Expanded Column1",{{"id", Int64.Type}, {"uuid", type text}, {"name", type text}, {"platform", type text}, {"distro", type text}, {"ip", type text}, {"last_scanned", Int64.Type}, {"plugin_feed_id", Int64.Type}, {"core_build", Int64.Type}, {"core_version", type text}, {"linked_on", Int64.Type}, {"last_connect", Int64.Type}, {"status", type text}, {"groups", type any}, {"supports_remote_logs", type logical}, {"network_uuid", type text}, {"network_name", type text}, {"profile_uuid", type text}, {"profile_name", type text}, {"supports_remote_settings", type logical}, {"asset_uuid", type text}, {"health", Int64.Type}, {"health_state_name", type text}, {"safe_mode", Int64.Type}, {"last_safe_mode", Int64.Type}, {"fredi_status", type logical}, {"runtime_scanning_health", Int64.Type}, {"nessus_scanning_health", Int64.Type}})
in
    #"Changed Type"

// Transform File (2)
let
    Source = (Parameter2 as binary) => let
    Source = Json.Document(Parameter2),
    #"Converted to Table" = Table.FromList(Source, Splitter.SplitByNothing(), null, null, ExtraValues.Error),
    #"Expanded Column1" = Table.ExpandRecordColumn(#"Converted to Table", "Column1", {"id", "uuid", "name", "platform", "distro", "ip", "last_scanned", "plugin_feed_id", "core_build", "core_version", "linked_on", "last_connect", "status", "groups", "supports_remote_logs", "network_uuid", "network_name", "profile_uuid", "profile_name", "supports_remote_settings", "asset_uuid", "health", "health_state_name", "safe_mode", "last_safe_mode", "fredi_status", "runtime_scanning_health", "nessus_scanning_health"}, {"id", "uuid", "name", "platform", "distro", "ip", "last_scanned", "plugin_feed_id", "core_build", "core_version", "linked_on", "last_connect", "status", "groups", "supports_remote_logs", "network_uuid", "network_name", "profile_uuid", "profile_name", "supports_remote_settings", "asset_uuid", "health", "health_state_name", "safe_mode", "last_safe_mode", "fredi_status", "runtime_scanning_health", "nessus_scanning_health"}),
    #"Changed Type" = Table.TransformColumnTypes(#"Expanded Column1",{{"id", Int64.Type}, {"uuid", type text}, {"name", type text}, {"platform", type text}, {"distro", type text}, {"ip", type text}, {"last_scanned", Int64.Type}, {"plugin_feed_id", Int64.Type}, {"core_build", Int64.Type}, {"core_version", type text}, {"linked_on", Int64.Type}, {"last_connect", Int64.Type}, {"status", type text}, {"groups", type any}, {"supports_remote_logs", type logical}, {"network_uuid", type text}, {"network_name", type text}, {"profile_uuid", type text}, {"profile_name", type text}, {"supports_remote_settings", type logical}, {"asset_uuid", type text}, {"health", Int64.Type}, {"health_state_name", type text}, {"safe_mode", Int64.Type}, {"last_safe_mode", Int64.Type}, {"fredi_status", type logical}, {"runtime_scanning_health", Int64.Type}, {"nessus_scanning_health", Int64.Type}})
in
    #"Changed Type"
in
    Source

// Sample File (3)
let
    Source = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "XDR Endpoints - Group.csv")),
    #"Filtered Hidden Files1" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    #"Renamed Columns1" = Table.RenameColumns(#"Filtered Hidden Files1", {"Name", "Source.Name"}),
    #"Removed Other Columns" = Table.SelectColumns(#"Renamed Columns1",{"Content", "Source.Name"}),
    Navigation1 = #"Removed Other Columns"{0}[Content]
in
    Navigation1

// Parameter3
#"Sample File (3)" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File (3)", Type="Binary", IsParameterQueryRequired=true]

// Transform Sample File (3)
let
    Source = Csv.Document(Parameter3,[Delimiter=",", Columns=87, Encoding=1252, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers"

// Transform File (3)
let
    Source = (Parameter3 as binary) => let
    Source = Csv.Document(Parameter3,[Delimiter=",", Columns=87, Encoding=1252, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers"
in
    Source

// SecurityReportingUsers
let
    SecurityReportingUsers = SP_V7_Files,
    #"Filtered Rows" = Table.SelectRows(SecurityReportingUsers, each Text.EndsWith([Name], "ADUsers_v7.csv"))
in
    #"Filtered Rows"

// AD_Computers
let
    Source = SP_V7_Files,
    #"Lowercased Text" = Table.TransformColumns(Source,{{"Name", Text.Lower, type text}}),
    #"Filtered Rows" = Table.SelectRows(#"Lowercased Text", each Text.EndsWith([Name], "computers_v7.csv")),
    #"Filtered Hidden Files1" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    #"Invoke Custom Function1" = Table.AddColumn(#"Filtered Hidden Files1", "Transform File", each #"Transform File"([Content])),
    #"Removed Other Columns1" = Table.SelectColumns(#"Invoke Custom Function1", {"Transform File"}),
    #"Expanded Table Column1" = Table.ExpandTableColumn(#"Removed Other Columns1", "Transform File", Table.ColumnNames(#"Transform File"(#"Sample File"))),
  #"Merged queries" = Table.NestedJoin(#"Expanded Table Column1", {"Business"}, BusinessShortCodes, {"Business"}, "BusinessShortCodes", JoinKind.LeftOuter),
  #"Expanded BusinessShortCodes" = Table.ExpandTableColumn(#"Merged queries", "BusinessShortCodes", {"ShortCode"}, {"ShortCode"}),
    #"Changed Type" = Table.TransformColumnTypes(#"Expanded BusinessShortCodes",{{"Name", type text}, {"DNSHostName", type text}, {"OperatingSystem", type text}, {"Enabled", type logical}, {"LastLogonDate", type datetime}, {"PasswordExpirationDate", type datetime}, {"Domain", type text}, {"Business", type text}}),
    #"Replaced Value" = Table.ReplaceValue(#"Changed Type","MacBlair","Macblair",Replacer.ReplaceText,{"Business"}),
    #"Create CleanName" = Table.AddColumn(#"Replaced Value", "CleanName", each if (Text.Contains([DNSHostName],".")) then Text.Upper(Text.BeforeDelimiter([DNSHostName],".")) else Text.Upper([Name])),
    #"Reordered Columns" = Table.ReorderColumns(#"Create CleanName",{"CleanName", "Name", "DNSHostName", "OperatingSystem", "Enabled", "LastLogonDate", "Domain", "Business"}),
  #"Create Key" = Table.AddColumn(#"Reordered Columns", "Key", each if [ShortCode] = null then
    "UNKNOWN-" & [CleanName]
else
    Text.Upper([ShortCode]) & "-" & Text.Upper([CleanName])),
    #"Removed Blank Rows" = Table.SelectRows(#"Create Key", each not List.IsEmpty(List.RemoveMatchingItems(Record.FieldValues(_), {"", null}))),
    #"Sorted Rows" = Table.Sort(#"Removed Blank Rows",{{"Enabled", Order.Descending}}),
    #"Removed Duplicates use Key" = Table.Distinct(#"Sorted Rows", {"Key"}),
    #"Replace null values in Password expiry column" = Table.ReplaceValue(#"Removed Duplicates use Key",null,#datetime(1601, 1, 1, 0, 0, 0),Replacer.ReplaceValue,{"PasswordExpirationDate"}),
    #"Added Password Status Column" = Table.AddColumn(#"Replace null values in Password expiry column", "Password", each if not (Date.Year([PasswordExpirationDate]) = 1601) then "Password Found" else null)
in
    #"Added Password Status Column"

// Traps_Computers
let
    Source = #"XDR Endpoint Details",
    #"Changed Type" = Table.TransformColumnTypes(Source,{{"Endpoint Name", type text}, {"Endpoint Type", type text}, {"Endpoint Status", type text}, {"Operating System", type text}, {"Agent Version", type text}, {"IP Address", type text}, {"User", type text}, {"Endpoint Alias", type any}, {"Last Seen", type text}, {"Content Version", type text}, {"Assigned Prevention Policy", type text}, {"Active Directory", type text}}),
    #"Create Column CleanName" = Table.AddColumn(
/* Add a column CleanName, this is used as a key field across all tables. */
#"Changed Type", "CleanName", each Text.Upper([Endpoint Name])),
  #"Add Business Column" = Table.AddColumn(#"Create Column CleanName", "Business", 
each if Text.Contains([Tags], "CPI") then "CPI" 
else if Text.Contains([Tags], "Chadwicks") then "Chadwicks"
else if Text.Contains([Tags], "GRAFHO") then "Grafton Head Office" 
else if Text.Contains([Tags], "Grafton") then "Group Shared Services"
else if Text.Contains([Tags], "IKH") then "IKH"
else if Text.Contains([Tags], "Isero") then "Isero"
else if Text.Contains([Tags], "Leyland") then "Leyland SDM"
else if Text.Contains([Tags], "Macblair") then "Macblair"
else if Text.Contains([Tags], "Mercaluz") then "Mercaluz"
else if Text.Contains([Tags], "Polvo") then "Polvo"
else if Text.Contains([Tags], "SalvadorEscoda") then "Salvador Escoda"
else if Text.Contains([Tags], "Selco") then "Selco"
else if Text.Contains([Tags], "Stairbox") then "Stairbox"
else if Text.Contains([Tags], "TGLynes") then "TG Lynes"
else if Text.Contains([Tags], "Woodies") then "Woodies"
else "Unallocated")
,
    #"Reordered Columns" = Table.ReorderColumns(#"Add Business Column",{"CleanName", "Endpoint Name", "Endpoint Alias", "Active Directory", "User", "Operating System", "Endpoint Status", "Agent Version", "Endpoint Type", "Last Seen", "Assigned Prevention Policy", "Content Version", "IP Address"}),
  #"Merged queries" = Table.NestedJoin(#"Reordered Columns", {"Business"}, BusinessShortCodes, {"Business"}, "BusinessShortCodes", JoinKind.LeftOuter),
  #"Expanded BusinessShortCodes" = Table.ExpandTableColumn(#"Merged queries", "BusinessShortCodes", {"ShortCode"}, {"ShortCode"}),
    #"Remove column ""Endpoint Alias""" = Table.RemoveColumns(#"Expanded BusinessShortCodes",{"Endpoint Alias"}),
  #"Added custom" = Table.AddColumn(#"Remove column ""Endpoint Alias""", "Key", each if [ShortCode] = null then
    "UNKNOWN-" & [CleanName]
else
    Text.Upper([ShortCode]) & "-" & Text.Upper([CleanName])),
    #"Sorted Rows on Last Seen Date" = Table.Sort(#"Added custom",{{"Last Seen", Order.Descending}}),
    #"Buffer Traps_Computers table" = Table.Buffer(#"Sorted Rows on Last Seen Date"),
    #"Removed Blank Rows" = Table.SelectRows(#"Buffer Traps_Computers table", each not List.IsEmpty(List.RemoveMatchingItems(Record.FieldValues(_), {"", null}))),
    #"Removed Duplicates use Key" = Table.Distinct(#"Removed Blank Rows", {"Key"}),
    #"Sorted Rows use CleanName" = Table.Sort(#"Removed Duplicates use Key",{{"CleanName", Order.Ascending}}),
    #"Renamed Columns" = Table.RenameColumns(#"Sorted Rows use CleanName",{{"Active Directory", "AD"}, {"Endpoint Status", "Status"}, {"Agent Version", "Traps Version"}, {"Operating System", "OS Name"}}),
    #"Identify CVE-2020-2049" = Table.AddColumn(#"Renamed Columns", "CVE-2020-2049",
/* Identify CVE-2020-2049 baased on user agent. Use a true/false value in an added column */    
each if Text.StartsWith([Traps Version], "7.2.") and [Content Version] = null then true 
else if Text.StartsWith([Traps Version], "7.2.") and Number.FromText(Text.Start([Content Version], 2)) < 15 then true 
else if Text.StartsWith([Traps Version], "7.1.") and [Content Version] = null then true 
else if Text.StartsWith([Traps Version], "7.1.") and Number.FromText(Text.Start([Content Version], 2)) < 15 then true 
else false),
    #"Identify CVE-2020-2020" = Table.AddColumn(#"Identify CVE-2020-2049", "CVE-2020-2020",
/* Identify CVE-2020-2020 based on user agent. Use a true/false value in an added column */
 each if Text.StartsWith([Traps Version], "7.1.1") then true 
else if Text.StartsWith([Traps Version], "7.1.0") then true 
else if Text.StartsWith([Traps Version], "7.0.2") then true 
else if Text.StartsWith([Traps Version], "7.0.1") then true 
else if Text.StartsWith([Traps Version], "7.0.0") then true 
else if Text.StartsWith([Traps Version], "6.1.6") then true 
else if Text.StartsWith([Traps Version], "6.1.5") then true 
else if Text.StartsWith([Traps Version], "6.1.4") then true 
else if Text.StartsWith([Traps Version], "6.1.3") then true 
else if Text.StartsWith([Traps Version], "6.1.2") then true 
else if Text.StartsWith([Traps Version], "6.1.1") then true 
else if Text.StartsWith([Traps Version], "6.1.0") then true 
else if Text.StartsWith([Traps Version], "5.0.5") then true 
else if Text.StartsWith([Traps Version], "5.0.6") then true 
else if Text.StartsWith([Traps Version], "5.0.8") then true 
else if Text.StartsWith([Traps Version], "5.0.9") then true 
else false),
    #"Identify CVE-2020-3041" = Table.AddColumn(#"Identify CVE-2020-2020", "CVE-2021-3041",
/* Identify CVE-2020-3041 based on user agent. Use a true/false value in an added column */
 each if Text.StartsWith([Traps Version], "7.2.3") and [Content Version] = null then true else if Text.StartsWith([Traps Version], "7.2.3") and Number.FromText(Text.Start([Content Version], 3)) < 171 then true else if Text.StartsWith([Traps Version], "7.2.2") then true else if Text.StartsWith([Traps Version], "7.2.1") then true else if Text.StartsWith([Traps Version], "7.2.0") then true else if Text.StartsWith([Traps Version], "6.1.7") then true else if Text.StartsWith([Traps Version], "6.1.6") then true else if Text.StartsWith([Traps Version], "6.1.5") then true else if Text.StartsWith([Traps Version], "6.1.4") then true else if Text.StartsWith([Traps Version], "6.1.3") then true else if Text.StartsWith([Traps Version], "6.1.2") then true else if Text.StartsWith([Traps Version], "6.1.1") then true else if Text.StartsWith([Traps Version], "6.1.0") then true else if Text.StartsWith([Traps Version], "5.0.") then true else false),
    #"Identify USB Compliance" = Table.AddColumn(#"Identify CVE-2020-3041", "USBDeviceControl",
/* Identify USB Device Compliance. Add a new column and set true/false depending on endpoint group membership */
each if [Assigned Extensions Policy] = null then false
else if Text.Contains([Assigned Extensions Policy], "Firewall and USB", Comparer.OrdinalIgnoreCase) then true
else if Text.Contains([Assigned Extensions Policy], "Windows Default", Comparer.OrdinalIgnoreCase) then false
else false),
    #"Identify HostFirewall Compliance" = Table.AddColumn(#"Identify USB Compliance", "HostFirewall",
/* Identify Host Firewall Compliance. Add a new column and set true/false depending on endpoint group membership */
each if [Assigned Extensions Policy] = null then false
else if Text.Contains([Assigned Extensions Policy], "Firewall and USB", Comparer.OrdinalIgnoreCase) then true
else if Text.Contains([Assigned Extensions Policy], "Windows Default", Comparer.OrdinalIgnoreCase) then false
else false),
    #"Identify W10Build" = Table.AddColumn(#"Identify HostFirewall Compliance", "W10Build", each if [OS Name] = "Windows 10" then Text.Replace([OS Version],"10.0.","") else 0),
    #"Change W10Build to Whole Number" = Table.TransformColumnTypes(#"Identify W10Build",{{"W10Build", Int64.Type}}),
    #"Import W10 Version and EOS Date" = Table.NestedJoin(#"Change W10Build to Whole Number", {"W10Build"}, 
/* Import version number, details and EOS Date from Windows10SupportDates */
Windows10SupportDates, {"Version Number"}, "Windows10SupportDates", JoinKind.LeftOuter),
    #"Expanded Windows10SupportDates" = Table.ExpandTableColumn(#"Import W10 Version and EOS Date", "Windows10SupportDates", {"Version Details", "Support End"}, {"Windows10SupportDates.Version Details", "Windows10SupportDates.Support End"}),
    #"Renamed Columns1" = Table.RenameColumns(#"Expanded Windows10SupportDates",{{"Windows10SupportDates.Support End", "W10_Support_End"}}),
    #"Add Tag Length Column" = Table.AddColumn(#"Renamed Columns1", "Tag Length", each Text.Length([Tags])),
    // This is here because Stairbox had one device with no hostname. This removes any rows that do not have a host name for the time being
    #"Filter Rows with no Endpoint Name" = Table.SelectRows(#"Add Tag Length Column", each [Endpoint Name] <> null and [Endpoint Name] <> ""),
    #"Sorted Rows" = Table.Sort(#"Filter Rows with no Endpoint Name",{{"Tags", Order.Descending}}),
    #"Add tags based on CleanName" = Table.AddColumn(#"Sorted Rows", "Clean Tags",
each if [Tags] <> "{""server_tags"": [], ""endpoint_tags"": []}" then [Tags] 
else if Text.StartsWith([CleanName], "cg-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Chadwicks], 'endpoint_tags': []}"
else if Text.StartsWith([CleanName], "rooney",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Chadwicks], 'endpoint_tags': []}"
else if Text.StartsWith([CleanName], "srvxa",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Polvo], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "CPIMFP-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [MFP], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "CPI-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [CPI], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "carlton",Comparer.OrdinalIgnoreCase) then "{'server_tags': [CPI], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "BBG-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [TGLynes], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "GDC-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Leyland], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "GMNI-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Macblair], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "GMROI-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Chadwicks], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "GRAF-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Grafton], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "grp-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Grafton], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "ho-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [GRAFHO], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "IKH",Comparer.OrdinalIgnoreCase) then "{'server_tags': [IKH], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "INHOUSE-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Chadwicks], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "isr",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Isero], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "LLINS",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Leyland], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "LSDM-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Leyland], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "MB",Comparer.OrdinalIgnoreCase) then "{'server_tags': [MacBlair], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "MFP-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [MFP], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "NB-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Polvo], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "S0",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Grafton], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "SB-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Stairbox], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "sbw",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Selco], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "sel-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Selco], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "SITETECH-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Chadwicks], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "stairbox",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Stairbox], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "TGL-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [TGLynes], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "WDS-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Woodies], 'endpoint_tags': []}" 
else if Text.StartsWith([CleanName], "WOODIES-",Comparer.OrdinalIgnoreCase) then "{'server_tags': [Chadwicks], 'endpoint_tags': []}" 
else "Unidentified Owner"),
    #"Reordered Columns1" = Table.ReorderColumns(#"Add tags based on CleanName",{"CleanName", "Clean Tags", "Tags", "Endpoint Name", "Endpoint Isolated", "Isolation Date", "Platform", "AD", "User", "Mac Address", "Network Interface", "OS Version", "Kernel Version", "Architecture", "Product Name", "Installation Type", "Golden Image ID", "OS Name", "IPv6 Address", "Status", "Domain", "Traps Version", "Endpoint Type", "Last Seen", "Content Release Timestamp", "Last Content Update Time", "Content Status", "Assigned Prevention Policy", "Assigned Extensions Policy", "Group Names", "Content Version", "Is EDR Enabled", "Content Auto Update", "Content Rollout Delay (days)", "Proxy", "Last Used Proxy", "Last Used Proxy Port", "Last Origin IP", "Last Origin IPv6", "Installation Package", "Endpoint ID", "Manual Protection Pause", "Install Date", "First Seen", "Scan Status", "Last Successful Scan", "Mobile ID", "Encryption Status", "Operational Status", "Auto Upgrade Status", "Last Upgrade Status", "Last Upgrade Status Time", "Last Upgrade Failure Reason", "Last Upgrade Source", "Disabled Capabilities", "Network Location", "Agent License Type", "Cloud License", "Cloud ID", "Cloud Info", "Host Insights", "Last Triage", "Is Forensics Enabled", "Version Type", "Token Hash", "Linux Operation Mode", "Managed Device", "System Uptime", "Backup Management", "Last Certificate Enforcement Fallback", "IP Address", "CVE-2020-2049", "CVE-2020-2020", "CVE-2021-3041", "USBDeviceControl", "HostFirewall", "W10Build", "Windows10SupportDates.Version Details", "W10_Support_End", "Tag Length"}),
    #"Sorted Rows1" = Table.Sort(#"Reordered Columns1",{{"Clean Tags", Order.Ascending}}),
    #"Remove the original Tags column" = Table.RemoveColumns(#"Sorted Rows1",{"Tags"}),
    #"Rename Clean Tags to tags" = Table.RenameColumns(#"Remove the original Tags column",{{"Clean Tags", "Tags"}}),
    #"Trimmed Text" = Table.TransformColumns(#"Rename Clean Tags to tags",{{"Status", Text.Trim, type text}})
in
    #"Trimmed Text"

// All_Computers
// Refactored per zai_all_computers_improvement_proposal.txt (Sections 4-5).
// Contract: one row per CleanName, same 66 output columns, same value
// semantics - except the documented bug fixes from the proposal:
//   F1: XDR endpoint type "Workstation" now maps to "Client" (the old
//       WORKSTATION->Client replace never fired after Text.Proper).
//   F2: " Macblair" leading-space typo fixed to "Macblair".
//   F5: BU tag/domain/prefix matching is now case-insensitive.
//   F6: Supported_OS is consistently text ("Supported"/"Unsupported"/
//       "Unknown") - was mixed logical/text. DAX consumers must be updated.
//   F7: missing Tenable agents yield null dates, not 1970-01-01.
// No Power Query engine exists in the authoring environment: validate in
// Power BI Desktop with the compare query in proposal Section 7 before
// merging.
let
    // One timestamp per refresh instead of per-row DateTime.LocalNow() (F14)
    RefreshedAt = DateTime.LocalNow(),

    // =========================================================================
    // Device spine - one row per CleanName (proposal 5.1, fixes F8 + F11).
    // A two-column keep-list replaces the old 100-name drop-list: immune to
    // upstream renames (MissingField.Error) and to new columns leaking in.
    // =========================================================================
    Source = Table.Combine({AD_Computers, Traps_Computers, EntraJoined}),
    Spine = Table.SelectColumns(
        Source,
        {"CleanName", "Source.Name"},
        MissingField.UseNull
    ),
    CleanRows = Table.SelectRows(
        Spine,
        each [CleanName] <> null and [CleanName] <> ""
    ),
    Devices = Table.Distinct(CleanRows, {"CleanName"}),

    // =========================================================================
    // Deterministic lookups (proposal 5.2, fixes F4 + F12).
    // Each lookup is narrow, sorted, buffered and deduped to exactly one row
    // per CleanName, so the LeftOuter joins below cannot fan out and the
    // four post-join Table.Distinct steps of the old code are gone.
    // The sort IS the keep-priority; Table.Buffer stops the engine folding
    // Table.Distinct ahead of Table.Sort - the same discipline the old
    // Tenable merge used (old lines 946-950).
    // =========================================================================

    // AD: prefer an enabled account, then the most recent logon.
    AD_Lookup = Table.Buffer(
        Table.Distinct(
            Table.Sort(
                Table.SelectColumns(
                    AD_Computers,
                    {"CleanName", "OperatingSystem", "Enabled", "LastLogonDate",
                     "Domain", "Business", "Password"}
                ),
                {{"Enabled", Order.Descending}, {"LastLogonDate", Order.Descending}}
            ),
            {"CleanName"}
        )
    ),

    // XDR: newest record wins. NB "Last Seen" is typed text in
    // Traps_Computers, so this is a lexicographic sort - only correct if the
    // export is ISO "yyyy-MM-dd...". If it is not, convert to datetime
    // before sorting (proposal 5.2 note).
    XDR_Lookup = Table.Buffer(
        Table.Distinct(
            Table.Sort(
                Table.SelectColumns(
                    Traps_Computers,
                    {"CleanName", "Last Seen", "AD", "CVE-2020-2020",
                     "CVE-2020-2049", "Domain", "Endpoint Type", "IP Address",
                     "OS Name", "Status", "Tags", "Traps Version", "User",
                     "W10_Support_End", "W10Build",
                     "Windows10SupportDates.Version Details"}
                ),
                {{"Last Seen", Order.Descending}}
            ),
            {"CleanName"}
        )
    ),

    // Entra: most recent logon wins.
    Entra_Lookup = Table.Buffer(
        Table.Distinct(
            Table.Sort(
                Table.SelectColumns(
                    EntraJoined,
                    {"CleanName", "Device ID", "OS Version",
                     "Device Enrollment Type", "Business", "Operating System",
                     "Enabled", "Device Name", "PasswordExpirationDate",
                     "LastLogonDate", "Password"}
                ),
                {{"LastLogonDate", Order.Descending}}
            ),
            {"CleanName"}
        )
    ),

    // Exclusions: no natural priority - alphabetical Key is deterministic.
    // Replace with a business rule if one exists.
    Exclusions_Lookup = Table.Buffer(
        Table.Distinct(
            Table.Sort(
                Table.SelectColumns(
                    Exclusions,
                    {"CleanName", "Key", "Comment", "Exclude from Illumio",
                     "ExcludeLAPS", "ExcludeSnow", "ExcludeTraps"}
                ),
                {{"Key", Order.Ascending}}
            ),
            {"CleanName"}
        )
    ),

    // Host inventory: no known duplicate CleanNames; distinct for safety.
    Inventory_Lookup = Table.Buffer(
        Table.Distinct(
            Table.SelectColumns(xdr_host_inventory, {"CleanName", "OS Caption"}),
            {"CleanName"}
        )
    ),

    // Illumio: newest heartbeat wins (source is already 1-row-per-Key).
    Illumio_Lookup = Table.Buffer(
        Table.Distinct(
            Table.Sort(
                Table.SelectColumns(
                    Illumio_Workloads,
                    {"CleanName", "enforcement", "agent_status",
                     "last_heartbeat_on"}
                ),
                {{"last_heartbeat_on", Order.Descending}}
            ),
            {"CleanName"}
        )
    ),

    // Tenable: newest last_connect wins - exactly what the old merge did.
    // Join key: the old query joined spine.CleanName to Tenable_Agents' raw
    // "name" (the hostname after Tenable_Agents' domain split, original
    // case). Tenable_Agents' own CleanName is the UPPER of the FULL name
    // from BEFORE that split, so joining on it would miss every agent whose
    // name carries a domain suffix. JoinName reproduces the old key,
    // uppercased so the case-sensitive join also matches lowercase
    // hostnames.
    Tenable_Lookup = Table.Buffer(
        Table.Distinct(
            Table.Sort(
                Table.AddColumn(
                    Table.SelectColumns(
                        Tenable_Agents,
                        {"name", "Agent Compliance", "Agent Groups",
                         "Agent State", "id", "last_connect", "last_scanned",
                         "status"}
                    ),
                    "JoinName",
                    each Text.Upper([name]),
                    type text
                ),
                {{"last_connect", Order.Descending}}
            ),
            {"JoinName"}
        )
    ),

    // =========================================================================
    // Merge the lookups in the original order (proposal 5.2).
    // No post-join Table.Distinct steps: the right-hand tables are already
    // one row per CleanName, so the joins cannot fan out.
    // =========================================================================
    JoinedAD = Table.ExpandTableColumn(
        Table.NestedJoin(
            Devices, {"CleanName"}, AD_Lookup, {"CleanName"},
            "AD_Computers", JoinKind.LeftOuter
        ),
        "AD_Computers",
        {"OperatingSystem", "Enabled", "LastLogonDate", "Domain", "Business",
         "Password"},
        {"AD_Computers.OperatingSystem", "AD_Computers.Enabled",
         "AD_Computers.LastLogonDate", "AD_Computers.Domain",
         "AD_Computers.Business", "AD_Computers.Password"}
    ),
    JoinedXDR = Table.ExpandTableColumn(
        Table.NestedJoin(
            JoinedAD, {"CleanName"}, XDR_Lookup, {"CleanName"},
            "Traps_Computers", JoinKind.LeftOuter
        ),
        "Traps_Computers",
        {"AD", "CVE-2020-2020", "CVE-2020-2049", "Domain", "Endpoint Type",
         "IP Address", "OS Name", "Status", "Tags", "Traps Version", "User",
         "W10_Support_End", "W10Build", "Windows10SupportDates.Version Details"},
        {"Traps_Computers.AD", "Traps_Computers.CVE-2020-2020",
         "Traps_Computers.CVE-2020-2049", "Traps_Computers.Domain",
         "Traps_Computers.Endpoint Type", "Traps_Computers.IP Address",
         "Traps_Computers.OS Name", "Traps_Computers.Status",
         "Traps_Computers.Tags", "Traps_Computers.Traps Version",
         "Traps_Computers.User", "Traps_Computers.W10_Support_End",
         "Traps_Computers.W10Build",
         "Traps_Computers.Windows10SupportDates.Version Details"}
    ),
    JoinedEntra = Table.ExpandTableColumn(
        Table.NestedJoin(
            JoinedXDR, {"CleanName"}, Entra_Lookup, {"CleanName"},
            "EntraJoined", JoinKind.LeftOuter
        ),
        "EntraJoined",
        {"CleanName", "Device ID", "OS Version", "Device Enrollment Type",
         "Business", "Operating System", "Enabled", "Device Name",
         "PasswordExpirationDate", "LastLogonDate", "Password"},
        {"EntraJoined.CleanName", "EntraJoined.Device ID",
         "EntraJoined.OS Version", "EntraJoined.Device Enrollment Type",
         "EntraJoined.Business", "EntraJoined.Operating System",
         "EntraJoined.Enabled", "EntraJoined.Device Name",
         "EntraJoined.PasswordExpirationDate", "EntraJoined.LastLogonDate",
         "EntraJoined.Password"}
    ),
    JoinedExclusions = Table.ExpandTableColumn(
        Table.NestedJoin(
            JoinedEntra, {"CleanName"}, Exclusions_Lookup, {"CleanName"},
            "Exclusions", JoinKind.LeftOuter
        ),
        "Exclusions",
        {"Comment", "Exclude from Illumio", "ExcludeLAPS", "ExcludeSnow",
         "ExcludeTraps"},
        {"Exclusions.Comment", "Exclusions.Exclude from Illumio",
         "Exclusions.ExcludeLAPS", "Exclusions.ExcludeSnow",
         "Exclusions.ExcludeTraps"}
    ),
    RenamedExclusionColumn = Table.RenameColumns(
        JoinedExclusions,
        {{"Exclusions.Exclude from Illumio", "Exclusions.ExcludeIllumio"}}
    ),
    JoinedInventory = Table.ExpandTableColumn(
        Table.NestedJoin(
            RenamedExclusionColumn, {"CleanName"}, Inventory_Lookup, {"CleanName"},
            "xdr_host_inventory", JoinKind.LeftOuter
        ),
        "xdr_host_inventory",
        {"OS Caption"},
        {"xdr_host_inventory.OS Caption"}
    ),
    JoinedIllumio = Table.ExpandTableColumn(
        Table.NestedJoin(
            JoinedInventory, {"CleanName"}, Illumio_Lookup, {"CleanName"},
            "workloader-wkld-export", JoinKind.LeftOuter
        ),
        "workloader-wkld-export",
        {"enforcement", "agent_status"},
        {"enforcement", "agent_status"}
    ),
    RenamedIllumioColumns = Table.RenameColumns(
        JoinedIllumio,
        {{"agent_status", "illumio_agent_status"}}
    ),
    JoinedTenable = Table.ExpandTableColumn(
        Table.NestedJoin(
            RenamedIllumioColumns, {"CleanName"}, Tenable_Lookup, {"JoinName"},
            "Tenable_Agents", JoinKind.LeftOuter
        ),
        "Tenable_Agents",
        {"Agent Compliance", "Agent Groups", "Agent State", "id",
         "last_connect", "last_scanned", "status"},
        {"Tenable_Agents.Agent Compliance", "Tenable_Agents.Agent Groups",
         "Tenable_Agents.Agent State", "Tenable_Agents.id",
         "Tenable_Agents.last_connect", "Tenable_Agents.last_scanned",
         "Tenable_Agents.status"}
    ),

    // =========================================================================
    // Helpers (proposal 5.4 / 5.5)
    // =========================================================================

    // Traps Status (old lines 866-873) - logic unchanged, extracted so the
    // rule is greppable and reusable.
    fnTrapsStatus = (status as nullable text, excluded as nullable text) as text =>
        if Text.Upper(excluded ?? "") = "EXCLUDE" then "Excluded"
        else if Text.Upper(status ?? "") = "DISCONNECTED" then "Active"
        else if Text.Upper(status ?? "") = "CONNECTION_LOST" then "Connection Lost"
        else if Text.Upper(status ?? "") = "UNINSTALLED" then "Uninstalled"
        else if Text.Upper(status ?? "") = "VDI_PENDING_LOGIN" then "Active"
        else if Text.Upper(status ?? "") = "CONNECTED" then "Active"
        else "Not installed",

    // OS "Type" (old lines 848-864). Fixes F1: the old WORKSTATION->Client
    // replace never fired (Text.Proper had already title-cased the value),
    // so the mapping is now a case-insensitive branch in the chain and the
    // Text.Proper + ReplaceValue steps are gone. Fixes F5: the separate
    // "Mac"/"mac" branches are merged into one case-insensitive branch.
    fnOSType = (os as nullable text, xdrEndpointType as nullable text) as text =>
        if Text.Contains(os ?? "", "Server", Comparer.OrdinalIgnoreCase) then "Server"
        else if Text.Contains(os ?? "", "Windows XP", Comparer.OrdinalIgnoreCase) then "Client"
        else if Text.Contains(os ?? "", "Windows 7", Comparer.OrdinalIgnoreCase) then "Client"
        else if Text.Contains(os ?? "", "Vista", Comparer.OrdinalIgnoreCase) then "Client"
        else if Text.Contains(os ?? "", "Windows 8", Comparer.OrdinalIgnoreCase) then "Client"
        else if Text.Contains(os ?? "", "Windows 10", Comparer.OrdinalIgnoreCase) then "Client"
        else if Text.Contains(os ?? "", "Windows 11", Comparer.OrdinalIgnoreCase) then "Client"
        else if Text.Contains(os ?? "", "Mac", Comparer.OrdinalIgnoreCase) then "Client"
        else if Text.Contains(os ?? "", "VMware", Comparer.OrdinalIgnoreCase) then "Virtual Host"
        else if Text.Contains(os ?? "", "Windows Embedded", Comparer.OrdinalIgnoreCase) then "Thin Client"
        else if Text.Upper(xdrEndpointType ?? "") = "WORKSTATION" then "Client"
        else if xdrEndpointType <> null then xdrEndpointType
        else "Undefined",

    // Supported_OS (old lines 883-900) - now consistently text (F6).
    // RefreshedAt is hoisted once per refresh (F14).
    // The UAT1001 device override stays in code (F10 deferral: moving it to
    // the Exclusions sheet requires editing the exclusions workbook, which
    // is not part of this PR).
    fnSupportedOS = (os as nullable text, cleanName as nullable text,
                     w10SupportEnd as nullable datetime) as text =>
        if Text.Contains(cleanName ?? "", "UAT1001") then "Supported"
        else if Text.Contains(os ?? "", "Windows 7") then "Unsupported"
        else if Text.Contains(os ?? "", "Server 2008 R2") then "Unsupported"
        else if Text.Contains(os ?? "", "Windows Server 2003") then "Unsupported"
        else if Text.Contains(os ?? "", "Windows XP") then "Unsupported"
        else if Text.Contains(os ?? "", "Windows?7") then "Unsupported"
        else if Text.Contains(os ?? "", "Server® 2008") then "Unsupported"
        else if Text.Contains(os ?? "", "Server 2012") then "Unsupported"
        else if Text.Contains(os ?? "", "Server 2016") then "Unsupported"
        else if Text.Contains(os ?? "", "Windows 11") then "Supported"
        else if Text.Contains(os ?? "", "LTSC") then "Supported"
        else if Text.Contains(os ?? "", "LTSB") then "Supported"
        else if Text.Contains(os ?? "", "Windows Embedded Standard") then "Supported"
        else if os = "" then "Unknown"
        else if Text.Contains(os ?? "", "Windows 10") and w10SupportEnd = null then "Unknown"
        else if Text.Contains(os ?? "", "Windows 10") and w10SupportEnd < RefreshedAt then "Unsupported"
        else "Supported",

    // Epoch seconds (UTC) -> datetimezone; null stays null (F7). The old
    // code replaced null with 0, producing 1970-01-01 sentinel dates.
    fnFromEpochUtc = (seconds as nullable number) as nullable datetimezone =>
        if seconds = null then null
        else #datetimezone(1970, 1, 1, 0, 0, 0, 0, 0) + #duration(0, 0, 0, seconds),

    // =========================================================================
    // Business Unit (proposal 5.3, fixes F2 + F5 + F16).
    // Pattern lists replace ~70 if/else branches. LIST ORDER = PRIORITY,
    // mirroring the original waterfall exactly: AD business -> Entra
    // business -> XDR tags -> AD domain -> machine-name prefix.
    // Entry shape: { {pattern, pattern, ...}, result } - the first entry
    // where any pattern matches wins; matching is case-insensitive. Same
    // idiom as the BusinessMap in Illumio_Workloads.
    // The six BU_* columns are kept so the output schema is unchanged
    // (proposal F17: dropping them needs a .pbix visual check first).
    // =========================================================================

    // Stage 4 - XDR tags (old lines 771-787; the "WOODIES" duplicate-case
    // branch is dropped now that matching is case-insensitive)
    TagPatterns = {
        {{"chadwicks"},      "Chadwicks"},
        {{"cpi"},            "CPI"},
        {{"leyland"},        "Leyland SDM"},
        {{"grafho"},         "Grafton Head Office"},
        {{"woodies"},        "Woodies"},
        {{"isero"},          "Isero"},
        {{"grafton"},        "Group Shared Services"},
        {{"ikh"},            "IKH"},
        {{"mfp"},            "MFP"},
        {{"macblair"},       "Macblair"},
        {{"polvo"},          "Polvo"},
        {{"tglynes"},        "TG Lynes"},
        {{"selco"},          "Selco"},
        {{"stairbox"},       "Stairbox"},
        {{"salvadorescoda"}, "Salvador Escoda"},
        {{"wooden windows"}, "Stairbox"}
    },

    // Stage 5 - AD domain (old lines 793-813; duplicated-case branches
    // dropped now that matching is case-insensitive - fixes F5)
    DomainPatterns = {
        {{"polvo"},          "Polvo"},
        {{"woodies"},        "Woodies"},
        {{"woerden"},        "Isero"},
        {{"graftonho"},      "Grafton Head Office"},
        {{"gmgb"},           "TG Lynes"},
        {{"chadwicks"},      "Chadwicks"},
        {{"gdc"},            "Leyland SDM"},
        {{"leyland"},        "Leyland SDM"},
        {{"selco"},          "Selco"},
        {{"buildbase"},      "GMGB"},
        {{"huwsgray"},       "GMGB"},
        {{"cbp"},            "Chadwicks"},
        {{"cpi"},            "CPI"},
        {{"gmroi"},          "Chadwicks"},
        {{"grafman"},        "CPI"},
        {{"ikh"},            "IKH"},
        {{"gmni"},           "Macblair"},
        {{"salvadorescoda"}, "Salvador Escoda"}
    },

    // Stage 6 - machine-name prefixes (old lines 818-832;
    // " Macblair" leading-space typo fixed to "Macblair" - F2)
    NamePrefixes = {
        {{"GDC"},     "Leyland SDM"},
        {{"LSDM"},    "Leyland SDM"},
        {{"GMGB"},    "Huws Gray"},
        {{"GMROI"},   "Chadwicks"},
        {{"FLB"},     "Frontline"},
        {{"TALTIL"},  "Woodies"},
        {{"KARDEX"},  "Isero"},
        {{"CG-"},     "Chadwicks"},
        {{"GRAF-"},   "Group Shared Services"},
        {{"BBG-"},    "TG Lynes"},
        {{"WDS-"},    "Woodies"},
        {{"WOODIES"}, "Woodies"},
        {{"MFP-"},    "MFP"},
        {{"MB-"},     "Macblair"}
    },

    // Stage 3 - EntraJoined.Business (old lines 755-767): exact-match
    // whitelist; 11 of the 13 old branches were identity mappings (F16).
    EntraBusinessMap = [
        Chadwicks      = "Chadwicks",
        CPI            = "CPI",
        #"Head Office" = "Grafton Head Office",
        IKH            = "IKH",
        Isero          = "Isero",
        #"Leyland SDM" = "Leyland SDM",
        Macblair       = "Macblair",
        MFP            = "MFP",
        Polvo          = "Polvo",
        Selco          = "Selco",
        #"TG Lynes"    = "TG Lynes",
        Woodies        = "Woodies"
    ],

    // First matching entry wins (list order = priority); returns null when
    // nothing matches or the value is null.
    fnMatchBU = (patterns as list, value as nullable text) as nullable text =>
        let
            hit = List.First(
                List.Select(
                    patterns,
                    (p) =>
                        value <> null
                        and List.AnyTrue(
                            List.Transform(
                                p{0},
                                (tag) =>
                                    Text.Contains(
                                        value, tag, Comparer.OrdinalIgnoreCase
                                    )
                            )
                        )
                ),
                null
            )
        in
            if hit = null then null else hit{1},

    fnMatchPrefix = (patterns as list, value as nullable text) as nullable text =>
        let
            hit = List.First(
                List.Select(
                    patterns,
                    (p) =>
                        value <> null
                        and List.AnyTrue(
                            List.Transform(
                                p{0},
                                (prefix) =>
                                    Text.StartsWith(
                                        value, prefix, Comparer.OrdinalIgnoreCase
                                    )
                            )
                        )
                ),
                null
            )
        in
            if hit = null then null else hit{1},

    // Stage 1 - AD business (old lines 740-742)
    #"Allocate the device to a BU (AD)" = Table.AddColumn(
        JoinedTenable,
        "BU_AD",
        each
            if [AD_Computers.Business] <> null
            then [AD_Computers.Business]
            else "None",
        type text
    ),

    // Stage 2 - source file (old lines 743-751). The five source-file
    // branches were unreachable dead code (F3): in the combined spine,
    // Source.Name is only ever null (AD rows), "XDR Endpoints -
    // Group_v7.csv" (Traps rows) or "EntraJoined_v7.csv" (Entra rows).
    // Deleted; the stage now simply carries BU_AD forward.
    #"Allocate the device to a BU using the input source" = Table.AddColumn(
        #"Allocate the device to a BU (AD)",
        "BU_ADSource",
        each [BU_AD],
        type text
    ),

    // Stage 3 - Entra business (old lines 752-767)
    #"Allocate the device to a BU using the Entra business column" = Table.AddColumn(
        #"Allocate the device to a BU using the input source",
        "Entra_Business",
        each
            if [BU_ADSource] <> "None" then [BU_ADSource]
            else if [EntraJoined.Business] = null then "None"
            else Record.FieldOrDefault(EntraBusinessMap, [EntraJoined.Business], "None"),
        type text
    ),

    // Stage 4 - XDR tags (old lines 768-788)
    #"Allocate the device to a BU using the XDR Tags" = Table.AddColumn(
        #"Allocate the device to a BU using the Entra business column",
        "BU_XDR_Tags",
        each
            if [Entra_Business] <> "None" then [Entra_Business]
            else fnMatchBU(TagPatterns, [Traps_Computers.Tags]) ?? "None",
        type text
    ),

    // Stage 5 - AD domain (old lines 789-814)
    #"Allocate the device to a BU using the Domain field" = Table.AddColumn(
        #"Allocate the device to a BU using the XDR Tags",
        "BU_XDR_Domain",
        each
            if [BU_XDR_Tags] <> "None" then [BU_XDR_Tags]
            else fnMatchBU(DomainPatterns, [AD_Computers.Domain]) ?? "None",
        type text
    ),

    // Stage 6 - machine name (old lines 815-832)
    #"Allocate the device to a BU using the machine name" = Table.AddColumn(
        #"Allocate the device to a BU using the Domain field",
        "BU_Machine_Name",
        each
            if [BU_XDR_Domain] <> "None" then [BU_XDR_Domain]
            else fnMatchPrefix(NamePrefixes, [CleanName]) ?? "None",
        type text
    ),

    // Final BU (old lines 833-834)
    #"This sets Business Unit to the value held in the transform above." = Table.AddColumn(
        #"Allocate the device to a BU using the machine name",
        "Business Unit",
        each
            if [BU_Machine_Name] <> "None"
            then [BU_Machine_Name]
            else "Unallocated",
        type text
    ),

    // Device Status (old lines 836-842) - logic unchanged. The old re-type
    // of EntraJoined.Enabled to logical was redundant (EntraJoined already
    // types it logical) and is dropped.
    #"Identify Device Status (Enabled/Disabled)" = Table.AddColumn(
        #"This sets Business Unit to the value held in the transform above.",
        "Device Status",
        each
            if [AD_Computers.Enabled] = true then "Enabled"
            else if [EntraJoined.Enabled] = true then "Enabled"
            else if [AD_Computers.Enabled] = false then "Disabled"
            else if [EntraJoined.Enabled] = false then "Disabled"
            else "Not in AD",
        type text
    ),

    // OS (old lines 843-847) - priority: host inventory, AD, XDR
    #"Identify Operating System from Snow, AD or XDR (traps)" = Table.AddColumn(
        #"Identify Device Status (Enabled/Disabled)",
        "OS",
        each
            if [xdr_host_inventory.OS Caption] <> null then [xdr_host_inventory.OS Caption]
            else if [AD_Computers.OperatingSystem] <> null then [AD_Computers.OperatingSystem]
            else if [Traps_Computers.OS Name] <> null then [Traps_Computers.OS Name]
            else "Unknown",
        type text
    ),

    // "Type" (old lines 848-864) - via fnOSType (F1 + F5 fixes)
    #"Identify OS Type (Client/Server)" = Table.AddColumn(
        #"Identify Operating System from Snow, AD or XDR (traps)",
        "Type",
        each fnOSType([OS], [Traps_Computers.Endpoint Type]),
        type text
    ),

    // Traps Status (old lines 866-873) - via fnTrapsStatus
    #"Identify Traps Status" = Table.AddColumn(
        #"Identify OS Type (Client/Server)",
        "Traps Status",
        each fnTrapsStatus([Traps_Computers.Status], [Exclusions.ExcludeTraps]),
        type text
    ),

    // LAPS Status (old lines 874-880) - logic unchanged
    #"Identify LAPS Status" = Table.AddColumn(
        #"Identify Traps Status",
        "LAPS Status",
        each
            if [AD_Computers.Password] = "Password Found" then "Compliant"
            else if [EntraJoined.Password] = "Password Found" then "Compliant"
            else if [Type] = "Virtual Host" then "Excluded"
            else if not Text.Contains([OS], "Windows", Comparer.OrdinalIgnoreCase) then "Excluded"
            else if Text.Upper([Exclusions.ExcludeLAPS]) = "EXCLUDE" then "Excluded"
            else "Not compliant",
        type text
    ),

    // Strip the "Microsoft " vendor prefix from OS (old line 881)
    #"Replaced Value" = Table.ReplaceValue(
        #"Identify LAPS Status",
        "Microsoft ",
        "",
        Replacer.ReplaceText,
        {"OS"}
    ),

    // W10 support end must be datetime for the Supported_OS comparison
    // (old line 882)
    #"Changed Type2" = Table.TransformColumnTypes(
        #"Replaced Value",
        {{"Traps_Computers.W10_Support_End", type datetime}}
    ),

    // Supported_OS (old lines 883-900) - text values now (F6)
    #"Identify if the OS is currently supported" = Table.AddColumn(
        #"Changed Type2",
        "Supported_OS",
        each fnSupportedOS([OS], [CleanName], [Traps_Computers.W10_Support_End]),
        type text
    ),

    // OS_Family (old lines 901-922) - logic unchanged
    #"Identify OS Family" = Table.AddColumn(
        #"Identify if the OS is currently supported",
        "OS_Family",
        each
            if [CleanName] = "UAT1008" then "Windows Embedded"
            else if Text.Contains([OS], "Windows 7") then "Windows 7"
            else if Text.Contains([OS], "Server 2008") then "Windows Server 2008"
            else if Text.Contains([OS], "Windows Server 2003") then "Windows Server 2003"
            else if Text.Contains([OS], "Windows XP") then "Windows XP"
            else if Text.Contains([OS], "Windows?7") then "Windows 7"
            else if Text.Contains([OS], "Server® 2008") then "Windows Server 2008"
            else if Text.Contains([OS], "Windows 10") then "Windows 10"
            else if Text.Contains([OS], "Windows Server 2012") then "Windows Server 2012"
            else if Text.Contains([OS], "Windows Server 2016") then "Windows Server 2016"
            else if Text.Contains([OS], "Windows Server 2019") then "Windows Server 2019"
            else if Text.Contains([OS], "Windows Server 2022") then "Windows Server 2022"
            else if Text.Contains([OS], "Embedded") then "Windows Embedded"
            else if Text.Contains([OS], "Windows 8") then "Windows 8"
            else if Text.Contains([OS], "Ubuntu") then "Linux"
            else if Text.Contains([OS], "Debian") then "Linux"
            else if Text.Contains([OS], "RHEL") then "Linux"
            else if Text.Contains([OS], "Oracle") then "Linux"
            else if Text.Contains([OS], "SLES") then "Linux"
            else if Text.Contains([OS], "Windows 11") then "Windows 11"
            else "Other",
        type text
    ),

    // Concern (old lines 923-927) - Supported_OS comparison updated for the
    // new text values (F6)
    #"Identify if the device is ""Of Concern"" i.e. not compliant" = Table.AddColumn(
        #"Identify OS Family",
        "Concern",
        each
            if [Traps Status] <> "Active" then true
            else if [LAPS Status] = "Not compliant" then true
            else if [Supported_OS] = "Unsupported" then true
            else false,
        type logical
    ),

    // Illumio Status (old lines 932-943) - logic unchanged. The three
    // device-specific overrides stay in code pending F10 (moving them to
    // the Exclusions sheet requires editing that workbook, out of scope).
    #"Identify Illumio Status" = Table.AddColumn(
        #"Identify if the device is ""Of Concern"" i.e. not compliant",
        "Illumio Status",
        each
            if [illumio_agent_status] = "active" then "Installed"
            else if [illumio_agent_status] = null and Text.Upper([Exclusions.ExcludeIllumio]) = "EXCLUDE" then "Excluded"
            else if [illumio_agent_status] = null and Text.Contains([CleanName], "CG-AZ-CTX", Comparer.OrdinalIgnoreCase) then "Excluded"
            else if [illumio_agent_status] = null and Text.Contains([CleanName], "SRVXAPROD", Comparer.OrdinalIgnoreCase) then "Excluded"
            else if [illumio_agent_status] = null and Text.Contains([CleanName], "sel-a-desktop", Comparer.OrdinalIgnoreCase) then "Excluded"
            else if [illumio_agent_status] = null and Text.Contains([OS_Family], "Server", Comparer.OrdinalIgnoreCase) then "Not Installed"
            else if [illumio_agent_status] = null and Text.Contains([OS_Family], "Linux", Comparer.OrdinalIgnoreCase) then "Not Installed"
            else "Not Required",
        type text
    ),

    // Tenable null handling (old lines 951-952) - kept for the two text
    // status columns
    #"Replace null values (Agent Compliance)" = Table.ReplaceValue(
        #"Identify Illumio Status",
        null,
        "Not Compliant",
        Replacer.ReplaceValue,
        {"Tenable_Agents.Agent Compliance"}
    ),
    #"Replace null values (Agent State)" = Table.ReplaceValue(
        #"Replace null values (Agent Compliance)",
        null,
        "Not Installed",
        Replacer.ReplaceValue,
        {"Tenable_Agents.Agent State"}
    ),

    // Epoch dates (old lines 953-957) - missing agents now yield null
    // instead of 1970-01-01 sentinel dates (F7); the redundant Int64
    // re-type is gone (Tenable_Agents already types these as Int64).
    #"Calc Date from last_connect epoch" = Table.AddColumn(
        #"Replace null values (Agent State)",
        "LastConnectDate",
        each fnFromEpochUtc([Tenable_Agents.last_connect]),
        type nullable datetimezone
    ),
    #"Calc date from last_scan epoch" = Table.AddColumn(
        #"Calc Date from last_connect epoch",
        "LastScanDate",
        each fnFromEpochUtc([Tenable_Agents.last_scanned]),
        type nullable datetimezone
    ),

    // Final column order: alphabetical, as before (old line 959). This
    // stays dynamic (uses the table's own column names) so it cannot break
    // on schema drift. The old mid-query 47-column literal reorder (old
    // line 865) is dropped - it was cosmetic and error-prone (F9).
    #"Reorder Columns" = Table.ReorderColumns(
        #"Calc date from last_scan epoch",
        List.Sort(
            Table.ColumnNames(#"Calc date from last_scan epoch"),
            Order.Ascending
        )
    )
in
    #"Reorder Columns"

// Refresh_Date
let
Source = #table(type table[LastRefresh=datetime], {{DateTime.LocalNow()}})
in
Source

// Windows10SupportDates
let
    Source = SP_V7_Files,
    #"Lowercased Text" = Table.TransformColumns(Source,{{"Name", Text.Lower, type text}}),
    #"Filtered Rows" = Table.SelectRows(#"Lowercased Text", each ([Name] = "w10buildsupport.xlsx")),
    #"Filtered Hidden Files1" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    #"Invoke Custom Function1" = Table.AddColumn(#"Filtered Hidden Files1", "Transform File (7)", each #"Transform File (7)"([Content])),
    #"Removed Other Columns1" = Table.SelectColumns(#"Invoke Custom Function1", {"Transform File (7)"}),
    #"Expanded Table Column1" = Table.ExpandTableColumn(#"Removed Other Columns1", "Transform File (7)", Table.ColumnNames(#"Transform File (7)"(#"Sample File (7)"))),
    #"Changed Type" = Table.TransformColumnTypes(#"Expanded Table Column1",{{"Version Number", Int64.Type}, {"Version Details", type any}, {"Support End", type date}})
in
    #"Changed Type"

// Exclusions
let
    Source = SP_V7_Files,
    #"Lowercased Text" = Table.TransformColumns(Source,{{"Name", Text.Lower, type text}}),
    #"Filtered Rows" = Table.SelectRows(#"Lowercased Text", each ([Name] = "exclusions_v7.xlsx")),
    #"Filtered Hidden Files1" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    #"Invoke Custom Function1" = Table.AddColumn(#"Filtered Hidden Files1", "Transform File (8)", each #"Transform File (8)"([Content])),
    #"Removed Other Columns1" = Table.SelectColumns(#"Invoke Custom Function1", {"Transform File (8)"}),
    #"Expanded Table Column1" = Table.ExpandTableColumn(#"Removed Other Columns1", "Transform File (8)", Table.ColumnNames(#"Transform File (8)"(#"Sample File (8)"))),
    #"Promoted Headers" = Table.PromoteHeaders(#"Expanded Table Column1", [PromoteAllScalars=true]),
    Custom1 = Table.RenameColumns(#"Promoted Headers",{{"Exclude from LAPS", "ExcludeLAPS"}, {"Exclude from Traps", "ExcludeTraps"} }),
    #"Append Selco Exclusions" = Table.Combine({Custom1, #"Selco Exclusions"}),
    #"Changed Type1" = Table.TransformColumnTypes(#"Append Selco Exclusions",{{"Name", type text}, {"ExcludeLAPS", type text}, {"ExcludeTraps", type text}, {"Comment", type text}}),
    #"Add Clean Name Column" = Table.AddColumn(#"Changed Type1", "CleanName", each Text.Upper([Name])),
    #"Filter Null Values" = Table.SelectRows(#"Add Clean Name Column", each [CleanName] <> null and [CleanName] <> ""),
  #"Merge Business Shortcodes" = Table.NestedJoin(#"Filter Null Values", {"Business"}, BusinessShortCodes, {"Business"}, "BusinessShortCodes", JoinKind.LeftOuter),
  #"Expanded BusinessShortCodes" = Table.ExpandTableColumn(#"Merge Business Shortcodes", "BusinessShortCodes", {"ShortCode"}, {"ShortCode"}),
  #"Changed column type" = Table.TransformColumnTypes(#"Expanded BusinessShortCodes", {{"ShortCode", type text}}, "en-US"),
  #"Create Key field" = Table.AddColumn(#"Changed column type", "Key", each if [ShortCode] = null then
    "UNKNOWN-" & [CleanName]
else
    Text.Upper([ShortCode]) & "-" & Text.Upper([CleanName])),
    #"Removed Duplicates (Use Key)" = Table.Distinct(#"Create Key field", {"Key"})
in
    #"Removed Duplicates (Use Key)"

// Domain_Admin
let
    Source = SP_V7_Files,
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "DomainAdmins_v7.csv")),
    #"Filtered Hidden Files1" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    #"Invoke Custom Function1" = Table.AddColumn(#"Filtered Hidden Files1", "Transform File (9)", each #"Transform File (9)"([Content])),
    #"Removed Other Columns1" = Table.SelectColumns(#"Invoke Custom Function1", {"Transform File (9)"}),
    #"Expanded Table Column1" = Table.ExpandTableColumn(#"Removed Other Columns1", "Transform File (9)", Table.ColumnNames(#"Transform File (9)"(#"Sample File (9)"))),
    #"Changed Type" = Table.TransformColumnTypes(#"Expanded Table Column1",{{"Domain", type text}, {"Name", type text}, {"enabled", type logical}, {"AccountNotDelegated", type logical}, {"LastLogondate", type datetime}}),
    #"Allocate Domain to Business" = Table.AddColumn(#"Changed Type", "BU", 
each if [Domain] = "frontline.graftonplc.net" then "Frontline" 
else if [Domain] = "GMGB.graftonplc.net" then "TG Lynes" 
else if [Domain] = "gmni.graftonplc.net" then "MacBlair" 
else if [Domain] = "gmroi.graftonplc.net" then "Chadwicks" 
else if [Domain] = "graftonplc.net" then "Group Shared Services" 
else if [Domain] = "graftonho.graftonplc.net" then "Grafton Head Office" 
else if [Domain] = "grafman.graftonplc.net" then "CPI" 
else if [Domain] = "inhouse.graftonplc.net" then "Chadwicks" 
else if [Domain] = "mfp.graftonplc.net" then "MFP" 
else if [Domain] = "selco.graftonplc.net" then "Selco" 
else if [Domain] = "test.graftonplc.net" then "Group Shared Services" 
else if [Domain] = "woodies.graftonplc.net" then "Woodies" 
else if [Domain] = "woerden.local" then "Isero" 
else if [Domain] = "polvo.loc" then "Polvo" 
else if [Domain] = "hq.leylandsdm.co.uk" then "Leyland SDM"
else if [Domain] = "IKH.Local" then "IKH"
else if [Domain] = "SalvadorEscoda.com" then "Salvador Escoda"
else "Unallocated"),
    #"Identify Service Accounts" = Table.AddColumn(#"Allocate Domain to Business", "ServiceAccount", 
each if Text.Contains([Name], "svc") then true 
else if Text.Contains([Name], "Domain Join") then true 
else if Text.Contains([Name], "InfosecReporting") then true 
else if Text.Contains([Name], "Service") then true 
else if Text.Contains([Name], "Veeam") then true 
else false),
    #"Sorted Rows" = Table.Sort(#"Identify Service Accounts",{{"LastLogondate", Order.Descending}})
in
    #"Sorted Rows"

// FileToDataTypeMapping
let
    Source = SP_V7_Files,
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "FileToDataTypeMapping_v7.csv")),
    #"Filtered Hidden Files1" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    #"Invoke Custom Function1" = Table.AddColumn(#"Filtered Hidden Files1", "Transform File (10)", each #"Transform File (10)"([Content])),
    #"Renamed Columns1" = Table.RenameColumns(#"Invoke Custom Function1", {"Name", "Source.Name"}),
    #"Removed Other Columns1" = Table.SelectColumns(#"Renamed Columns1", {"Source.Name", "Transform File (10)"}),
    #"Expanded Table Column1" = Table.ExpandTableColumn(#"Removed Other Columns1", "Transform File (10)", Table.ColumnNames(#"Transform File (10)"(#"Sample File (10)"))),
    #"Changed Type" = Table.TransformColumnTypes(#"Expanded Table Column1",{{"Source.Name", type text}, {"Column1", type text}, {"Column2", type text}, {"Column3", type text}}),
    #"Promoted Headers" = Table.PromoteHeaders(#"Changed Type", [PromoteAllScalars=true]),
    #"Changed Type1" = Table.TransformColumnTypes(#"Promoted Headers",{{"FileToDataTypeMapping_v7.csv", type text}, {"Name", type text}, {"Data Supplied", type text}, {"Type", type text}}),
    #"Removed Columns" = Table.RemoveColumns(#"Changed Type1",{"FileToDataTypeMapping_v7.csv"}),
    #"Sorted Rows" = Table.Sort(#"Removed Columns",{{"Type", Order.Ascending}})
in
    #"Sorted Rows"

// SMB
let
    Source = SP_V7_Files,
    #"Filtered Rows" = Table.SelectRows(Source,
each Text.StartsWith([Name], "ad_scanner_smb_", Comparer.OrdinalIgnoreCase)
and Text.EndsWith([Name], "_v7.txt", Comparer.OrdinalIgnoreCase)),
    #"Filtered Hidden Files1" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    #"Invoke Custom Function1" = Table.AddColumn(#"Filtered Hidden Files1", "Transform File (11)", each #"Transform File (11)"([Content])),
    #"Renamed Columns1" = Table.RenameColumns(#"Invoke Custom Function1", {"Name", "Source.Name"}),
    #"Removed Other Columns1" = Table.SelectColumns(#"Renamed Columns1", {"Source.Name", "Transform File (11)"}),
    #"Expanded Table Column1" = Table.ExpandTableColumn(#"Removed Other Columns1", "Transform File (11)", Table.ColumnNames(#"Transform File (11)"(#"Sample File (11)"))),
    #"Changed Type" = Table.TransformColumnTypes(#"Expanded Table Column1",{{"Source.Name", type text}, {"Column1", type text}, {"Column2", type text}, {"Column3", type text}, {"Column4", type text}, {"Column5", type text}, {"Column6", type text}, {"Column7", type text}, {"Column8", type text}, {"Column9", type text}, {"Column10", type text}}),
    #"Promoted Headers" = Table.PromoteHeaders(#"Changed Type", [PromoteAllScalars=true]),
    #"Renamed Columns" = Table.RenameColumns(#"Promoted Headers",{{Table.ColumnNames(#"Promoted Headers"){0}, "Source"}}),
    #"Filtered Rows1" = Table.SelectRows(#"Renamed Columns", each ([SMB1 with dialect NT LM 0.12] <> "SMB1 with dialect NT LM 0.12")),
    #"Split the FQDN to seperate ComputerName and Domain" = Table.SplitColumn(#"Filtered Rows1", "Computer", 
/* split the FQDN to give a separate computername and domain name */
Splitter.SplitTextByEachDelimiter({"."}, QuoteStyle.Csv, false), {"Computer.1", "Computer.2"}),
    #"Changed Type2" = Table.TransformColumnTypes(#"Split the FQDN to seperate ComputerName and Domain",{{"Computer.1", type text}, {"Computer.2", type text}}),
    #"Rename Columns to reflect the split" = Table.RenameColumns(#"Changed Type2",{{"Computer.1", "CleanName"}, {"Computer.2", "Domain"}}),
    #"Added Conditional Column" = Table.AddColumn(#"Rename Columns to reflect the split", "SMBv1", 
/* Identify SMBv1 from multiple message types */
each if [SMB1 with dialect NT LM 0.12] = "Yes" then "Yes" 
else if [SMB1 Sign Required] = "Yes" then "Yes" else "No"),
    #"Add SMB Signing Configured" = Table.AddColumn(#"Added Conditional Column", "SMB Signing Configured", each 
if [SMB Port Open] = "No" 
   then "No" 
else if [SMB Port Open] = "Yes" and [SMB2 and SMB3 message Signature Required] = "Yes"
   then "Yes" 
else "No"),
    #"Add Business" = Table.AddColumn(#"Add SMB Signing Configured", "Business", each if Text.Contains([Source], "GMGB") then "TG Lynes"
else if Text.Contains([Source], "gmni") then "Macblair"
else if Text.Contains([Source], "gmroi") then "Chadwicks"
else if Text.Contains([Source], "grafman") then "CPI"
else if Text.Contains([Source], "graftonho") then "Grafton Head Office"
else if [Source] = "ad_scanner_smb_graftonplc.net.txt" then "Group Shared Services"
else if Text.Contains([Source], "leyland") then "Leyland"
else if Text.Contains([Source], "ikh") then "IKH"
else if Text.Contains([Source], "inhouse") then "Chadwicks"
else if Text.Contains([Source], "mfp") then "MFP"
else if Text.Contains([Source], "POLVO") then "Polvo"
else if Text.Contains([Source], "selco") then "Selco"
else if Text.Contains([Source], "test") then "Group Shared Services"
else if Text.Contains([Source], "woerden") then "Isero"
else if Text.Contains([Source], "woodies") then "Woodies"
else if Text.Contains([Source], "salvadorescoda") then "Salvador Escoda"
else "Unallocated"),
    #"Filtered Rows2" = Table.SelectRows(#"Add Business", each ([Business] <> "MFP")),
  #"Merged queries" = Table.NestedJoin(#"Filtered Rows2", {"Business"}, BusinessShortCodes, {"Business"}, "BusinessShortCodes", JoinKind.LeftOuter),
  #"Expanded BusinessShortCodes" = Table.ExpandTableColumn(#"Merged queries", "BusinessShortCodes", {"ShortCode"}, {"ShortCode"}),
  #"Add Key" = Table.AddColumn(#"Expanded BusinessShortCodes", "Key", each if [ShortCode] = null then
    "UNKNOWN-" & [CleanName]
else
    Text.Upper([ShortCode]) & "-" & Text.Upper([CleanName]))
in
    #"Add Key"

// XDR Versions
let
    Query1 = SP_V7_Files,
    #"Filtered Rows" = Table.SelectRows(Query1, each ([Name] = "XDR_Approved_Versions_v7.xlsx")),
    #"Filtered Hidden Files1" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    #"Invoke Custom Function1" = Table.AddColumn(#"Filtered Hidden Files1", "Transform File (12)", each #"Transform File (12)"([Content])),
    #"Renamed Columns1" = Table.RenameColumns(#"Invoke Custom Function1", {"Name", "Source.Name"}),
    #"Removed Other Columns1" = Table.SelectColumns(#"Renamed Columns1", {"Source.Name", "Transform File (12)"}),
    #"Expanded Table Column1" = Table.ExpandTableColumn(#"Removed Other Columns1", "Transform File (12)", Table.ColumnNames(#"Transform File (12)"(#"Sample File (12)"))),
    #"Changed Type" = Table.TransformColumnTypes(#"Expanded Table Column1",{{"Source.Name", type text}, {"Column1", type text}, {"Column2", type text}}),
    #"Promoted Headers" = Table.PromoteHeaders(#"Changed Type", [PromoteAllScalars=true]),
    #"Changed Type1" = Table.TransformColumnTypes(#"Promoted Headers",{{"XDR_Approved_Versions_v7.xlsx", type text}, {"Agent Version", type text}, {"Approved", type text}}),
    #"Removed Columns" = Table.RemoveColumns(#"Changed Type1",{"XDR_Approved_Versions_v7.xlsx"})
in
    #"Removed Columns"

// Users
let
    Source = SP_V7_Files,
    #"Filtered Rows" = Table.SelectRows(Source, each [Name] = "ADUsers_v7.csv"),
    #"Filtered Hidden Files1" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    #"Filtered Hidden Files2" = Table.SelectRows(#"Filtered Hidden Files1", each [Attributes]?[Hidden]? <> true),
    #"Invoke Custom Function1" = Table.AddColumn(#"Filtered Hidden Files2", "Transform File (24)", each #"Transform File (24)"([Content])),
    #"Renamed Columns1" = Table.RenameColumns(#"Invoke Custom Function1", {"Name", "Source.Name"}),
    #"Removed Other Columns1" = Table.SelectColumns(#"Renamed Columns1", {"Source.Name", "Transform File (24)"}),
    #"Expanded Table Column1" = Table.ExpandTableColumn(#"Removed Other Columns1", "Transform File (24)", Table.ColumnNames(#"Transform File (24)"(#"Sample File (24)"))),
    #"Changed Type1" = Table.TransformColumnTypes(#"Expanded Table Column1",{{"Source.Name", type text}, {"name", type text}, {"created", type datetime}, {"enabled", type logical}, {"Last Bad Password Logon Attempt", type text}, {"LastLogonDate", type datetime}, {"badPwdCount", Int64.Type}, {"PasswordLastSet", type datetime}, {"PasswordNeverExpires", type logical}, {"msExchRecipientTypeDetails", Int64.Type}, {"userprincipalname", type text}, {"SamAccountName", type text}, {"Passsword Age", Int64.Type}, {"DistinguishedName", type text}, {"Group Membership", type text}}),
    #"Rename Password Age - Corrects error in PS scripts" = Table.RenameColumns(#"Changed Type1",{{"Passsword Age", "Password Age"}}),
    #"Changed Type" = Table.TransformColumnTypes(#"Rename Password Age - Corrects error in PS scripts",{{"Source.Name", type text}, {"name", type text}, {"created", type datetime}, {"enabled", type logical}, {"Last Bad Password Logon Attempt", type text}, {"LastLogonDate", type datetime}, {"badPwdCount", Int64.Type}, {"PasswordLastSet", type datetime}, {"PasswordNeverExpires", type logical}, {"msExchRecipientTypeDetails", Int64.Type}, {"userprincipalname", type text}, {"SamAccountName", type text}, {"Password Age", Int64.Type}, {"DistinguishedName", type text}, {"Group Membership", type text}}),
    #"Replaced Value" = Table.ReplaceValue(#"Changed Type",null,0,Replacer.ReplaceValue,{"msExchRecipientTypeDetails"}),
    #"Allocate entry to BU using Source filenames" = Table.AddColumn(#"Replaced Value", "BU", 
each if Text.Contains([Source.Name], "chadwicks", Comparer.OrdinalIgnoreCase) then "Chadwicks" 
else if Text.Contains([Source.Name], "grafman", Comparer.OrdinalIgnoreCase) then "CPI" 
else if Text.Contains([Source.Name], "gmgb", Comparer.OrdinalIgnoreCase) then "TG Lynes" 
else if Text.Contains([Source.Name], "gmroi", Comparer.OrdinalIgnoreCase) then "Chadwicks" 
else if Text.Contains([Source.Name], "graftonho", Comparer.OrdinalIgnoreCase) then "Grafton Head Office" 
else if Text.Contains([Source.Name], "users_graftonplc", Comparer.OrdinalIgnoreCase) then "Group Shared Services" 
else if Text.Contains([Source.Name], "inhouse", Comparer.OrdinalIgnoreCase) then "Chadwicks" 
else if Text.Contains([Source.Name], "gmni", Comparer.OrdinalIgnoreCase) then "MacBlair" 
else if Text.Contains([Source.Name], "mfp", Comparer.OrdinalIgnoreCase) then "MFP" 
else if Text.Contains([Source.Name], "selco", Comparer.OrdinalIgnoreCase) then "Selco" 
else if Text.Contains([Source.Name], "woodies", Comparer.OrdinalIgnoreCase) then "Woodies" 
else if Text.Contains([Source.Name], "IKH",Comparer.OrdinalIgnoreCase) then "IKH" 
else if Text.Contains([Source.Name], "Isero", Comparer.OrdinalIgnoreCase) then "Isero" 
else if Text.Contains([Source.Name], "Polvo", Comparer.OrdinalIgnoreCase) then "Polvo"
else if Text.Contains([Source.Name], "Leyland", Comparer.OrdinalIgnoreCase) then "Leyland" 
 




else "Unallocated"),
    #"Identify if Password Age is of concern" = Table.AddColumn(#"Allocate entry to BU using Source filenames", "OldPassword", 
/* Identify if Password Age is of concern */
each if [#"Password Age"] <> null then 
  if [#"Password Age"] > 365 and [PasswordNeverExpires] = false and [enabled] = true then true 
  else false 
else false),
    #"Convert DN to FQDN" = Table.AddColumn(#"Identify if Password Age is of concern", "Domain", 
/* Convert Distinguished NAme to Fully Qualified Domain Name */
each if Text.EndsWith([DistinguishedName], ",DC=graftonho,DC=graftonplc,DC=net") then "graftonho.graftonplc.net" 
else if Text.EndsWith([DistinguishedName], ",DC=GMGB,DC=graftonplc,DC=net") then "gmgb.graftonplc.net" 
else if Text.EndsWith([DistinguishedName], "DC=buildbase,DC=co,DC=uk") then "buildbase.co.uk" 
else if Text.EndsWith([DistinguishedName], ",DC=gmroi,DC=graftonplc,DC=net") then "gmroi.graftonplc.net" 
else if Text.EndsWith([DistinguishedName], ",DC=chadwicks,DC=local") then "chadwicks.local" 
else if Text.EndsWith([DistinguishedName], ",DC=grafman,DC=graftonplc,DC=net") then "grafman.graftonplc.net" 
else if Text.EndsWith([DistinguishedName], ",DC=frontline,DC=graftonplc,DC=net") then "frontline.graftonplc.net" 
else if Text.EndsWith([DistinguishedName], ",DC=grafton,DC=wan") then "grafton.wan" 
else if Text.EndsWith([DistinguishedName], ",DC=Heitons,DC=local") then "Heitons.local" 
else if Text.EndsWith([DistinguishedName], ",DC=inhouse,DC=graftonplc,DC=net") then "inhouse.graftonplc.net" 
else if Text.EndsWith([DistinguishedName], ",DC=in-house,DC=lan") then "in-house.lan" 
else if Text.EndsWith([DistinguishedName], ",DC=gmni,DC=graftonplc,DC=net") then "gmni.graftonplc.net" 
else if Text.EndsWith([DistinguishedName], ",DC=mfp,DC=graftonplc,DC=net") then "mfp.graftonplc.net" 
else if Text.EndsWith([DistinguishedName], ",DC=selco,DC=graftonplc,DC=net") then "selco.graftonplc.net" 
else if Text.EndsWith([DistinguishedName], ",DC=test,DC=graftonplc,DC=net") then "test.graftonplc.net" 
else if Text.EndsWith([DistinguishedName], ",DC=woodies,DC=graftonplc,DC=net") then "woodies.graftonplc.net" 
else if Text.EndsWith([DistinguishedName], ",DC=graftonplc,DC=net") then "graftonplc.net" 
else if Text.EndsWith([DistinguishedName], ",DC=IKH,DC=LOCAL", Comparer.OrdinalIgnoreCase) then "ikh.local" 
else if Text.EndsWith([DistinguishedName], ",DC=woerden,DC=local", Comparer.OrdinalIgnoreCase) then "woerden.local (Isero)"
else if Text.EndsWith([DistinguishedName], ",DC=polvo,DC=LOC", Comparer.OrdinalIgnoreCase) then "polvo.loc"
else if Text.EndsWith([DistinguishedName], ",DC=hq,DC=leylandsdm,DC=co,DC=uk", Comparer.OrdinalIgnoreCase) then "leylandsdm.co.uk"   
else "Unknown"),
    #"Identify if the user object is a shared mailbox" = Table.AddColumn(#"Convert DN to FQDN", "SharedMailbox", 
/* Identify if user object is a shared mailbox */
each if [msExchRecipientTypeDetails] = 34359738368 then true 
else false),
    #"Identify if the user object is a service account" = Table.AddColumn(#"Identify if the user object is a shared mailbox", "ServiceAccount", 
/* Identify if the user object is a service account */
each if Text.Contains([DistinguishedName], ",OU=Service Accounts,") then true 
else if Text.StartsWith([#"SamAccountName"], "svc_") then true 
else if Text.StartsWith([#"SamAccountName"], "svc-") then true 
else if Text.StartsWith([#"SamAccountName"], "SVC_") then true 
else false),
    #"Identify if the user object is a user mailbox" = Table.AddColumn(#"Identify if the user object is a service account", "UserMailbox", 
/* Identify the user object as a user mailbox (as opposed to a shared mailbox) */
each if [msExchRecipientTypeDetails] = 2147483648 then true else false)
in
    #"Identify if the user object is a user mailbox"

// SecurityReporting_AD
let
    Source = SP_V7_Files,
    #"Filtered Rows" = Table.SelectRows(Source, each Text.EndsWith([Name], "Computers_v7.csv")),
    #"Renamed Columns" = Table.RenameColumns(#"Filtered Rows",{{"Name", "ADFileName"}})
in
    #"Renamed Columns"

// SecurityReporting_DA
let
    Source = SP_V7_Files,
    #"Filtered Rows" = Table.SelectRows(Source, each Text.EndsWith([Name], "DomainAdmins_v7.csv"))
in
    #"Filtered Rows"

// SecurityReporting_SMB
let
    Source = SP_V7_Files,
    #"Filtered Rows" = Table.SelectRows(Source, each Text.Contains([Name], "_smb_") and Text.EndsWith([Name],"v7.txt"))
in
    #"Filtered Rows"

// InTune
let
    Source = SP_V7_Files,
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "Intune.csv")),
    #"Filtered Hidden Files1" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    #"Invoke Custom Function1" = Table.AddColumn(#"Filtered Hidden Files1", "Transform File (14)", each #"Transform File (14)"([Content])),
    #"Renamed Columns1" = Table.RenameColumns(#"Invoke Custom Function1", {"Name", "Source.Name"}),
    #"Removed Other Columns1" = Table.SelectColumns(#"Renamed Columns1", {"Source.Name", "Transform File (14)"}),
    #"Expanded Table Column1" = Table.ExpandTableColumn(#"Removed Other Columns1", "Transform File (14)", Table.ColumnNames(#"Transform File (14)"(#"Sample File (14)"))),
    #"Remove Unused Columns" = Table.RemoveColumns(#"Expanded Table Column1",{"Enrollment date", "Last check-in"}),
    #"Duplicated Column UPN" = Table.DuplicateColumn(#"Remove Unused Columns", "Primary user UPN", "Primary user UPN - Copy"),
    #"Split UPN to give user and domain" = Table.SplitColumn(#"Duplicated Column UPN", "Primary user UPN - Copy", Splitter.SplitTextByEachDelimiter({"@"}, QuoteStyle.Csv, false), {"Primary user UPN - Copy.1", "Primary user UPN - Copy.2"}),
    #"Changed Type on UPN Columns" = Table.TransformColumnTypes(#"Split UPN to give user and domain",{{"Primary user UPN - Copy.1", type text}, {"Primary user UPN - Copy.2", type text}}),
    #"Remove the User UPN Column" = Table.RemoveColumns(#"Changed Type on UPN Columns",{"Primary user UPN - Copy.1"}),
    #"Rename Column UPN2 -> Domains" = Table.RenameColumns(#"Remove the User UPN Column",{{"Primary user UPN - Copy.2", "Domain"}}),
    #"Duplicated Column1" = Table.DuplicateColumn(#"Rename Column UPN2 -> Domains", "OS version", "OS version - Copy"),
    #"Remove OS Copy column" = Table.RemoveColumns(#"Duplicated Column1",{"OS version - Copy"}),
    #"Duplicated Column2" = Table.DuplicateColumn(#"Remove OS Copy column", "OS version", "OS version - Copy"),
    #"Split the OS version number" = Table.SplitColumn(#"Duplicated Column2", "OS version - Copy", Splitter.SplitTextByDelimiter(".", QuoteStyle.Csv), {"OS version - Copy.1", "OS version - Copy.2", "OS version - Copy.3", "OS version - Copy.4"}),
    #"Remove the minor version numbers" = Table.RemoveColumns(#"Split the OS version number",{"OS version - Copy.3", "OS version - Copy.4"}),
    #"Combine the Major version numbers" = Table.CombineColumns(#"Remove the minor version numbers",{"OS version - Copy.1", "OS version - Copy.2"},Combiner.CombineTextByDelimiter(".", QuoteStyle.None),"OS_Truncated"),
    #"Filtered Rows1" = Table.SelectRows(#"Combine the Major version numbers", each ([OS version] <> "0.0.0.0") and ([_OSType] <> "Windows")),
    #"Change OS Column to type Number" = Table.TransformColumnTypes(#"Filtered Rows1",{{"OS_Truncated", type number}}),
    #"Identify if mobile OS is supported." = Table.AddColumn(#"Change OS Column to type Number", "Supported", 
/* Identify if the mobile OS is still supported */
each if [Model] = "iPhone 5S" then "Unsupported" else if [Model] = "iPhone 6" then "Unsupported" else if [Model] = "iPhone 6 Plus" then "Unsupported" else if (Text.Contains([_OSType], "Android") and [OS_Truncated]<8.1) then "Unsupported" else "Supported"),
    #"Identify OS Patch status" = Table.AddColumn(#"Identify if mobile OS is supported.", "Patched", 
/* Identify OS Patch Status */
each if [Supported] = "Supported" and [OS_Truncated]>14.7 and (Text.Contains([_OSType], "iOS")) then "Patched"  
else if [Supported] = "Supported" and [OS_Truncated]>=11.0 and (Text.Contains([_OSType], "Android")) then "Patched" 
else "Unpatched")
in
    #"Identify OS Patch status"

// Selco Exclusions
let
    Source = SharePoint.Files("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "SelcoExclusions_v7.csv")),
    #"Filtered Hidden Files1" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    #"Invoke Custom Function1" = Table.AddColumn(#"Filtered Hidden Files1", "Transform File (16)", each #"Transform File (16)"([Content])),
    #"Renamed Columns1" = Table.RenameColumns(#"Invoke Custom Function1", {"Name", "Source.Name"}),
    #"Removed Other Columns1" = Table.SelectColumns(#"Renamed Columns1", {"Source.Name", "Transform File (16)"}),
    #"Expanded Table Column1" = Table.ExpandTableColumn(#"Removed Other Columns1", "Transform File (16)", Table.ColumnNames(#"Transform File (16)"(#"Sample File (16)"))),
    #"Changed Type" = Table.TransformColumnTypes(#"Expanded Table Column1",{{"Source.Name", type text}, {"Column1", type text}}),
    #"Removed Columns" = Table.RemoveColumns(#"Changed Type",{"Source.Name"}),
    #"Replaced Value" = Table.ReplaceValue(#"Removed Columns","""","",Replacer.ReplaceText,{"Column1"}),
    #"Promoted Headers" = Table.PromoteHeaders(#"Replaced Value", [PromoteAllScalars=true]),
    #"Changed Type1" = Table.TransformColumnTypes(#"Promoted Headers",{{"name", type text}}),
    #"Add Exclude LAPS (Calculated)" = Table.AddColumn(#"Changed Type1", "ExcludeLAPS", each "Exclude"),
    #"Add Exclude Traps (Calculated)" = Table.AddColumn(#"Add Exclude LAPS (Calculated)", "ExcludeTraps", each "Exclude"),
    #"Add comment (Calculated)" = Table.AddColumn(#"Add Exclude Traps (Calculated)", "Comment", each "Selco Branch Listeners & Clusters"),
    #"Add Exclude Illumio (Calculated)" = Table.AddColumn(#"Add comment (Calculated)", "ExcludeIllumio", each "Exclude"),
  #"Add Business" = Table.AddColumn(#"Add Exclude Illumio (Calculated)", "Business", each "Selco"),
    #"Renamed Columns2" = Table.RenameColumns(#"Add Business",{{"ExcludeIllumio", "Exclude from Illumio"},{"name", "Name"}})
in
    #"Renamed Columns2"

// xdr_host_inventory
let
    BusinessMap = {
        {{"grafman", "cpi"},                  "CPI"},
        {{"gmroi", "chadwicks", "inhouse"},   "Chadwicks"},
        {{"graftonho", "grafho"},             "Grafton Head Office"},
        {{"test", "grafton"},                 "Group Shared Services"},
        {{"ikh"},                             "IKH"},
        {{"woerden", "isero"},                "Isero"},
        {{"leyland"},                         "Leyland SDM"},
        {{"gmni", "macblair"},                "Macblair"},
        {{"mercaluz"},                        "Mercaluz"},
        {{"polvo"},                           "Polvo"},
        {{"salvadorescoda"},                  "Salvador Escoda"},
        {{"selco"},                           "Selco"},
        {{"stairbox"},                        "Stairbox"},
        {{"gmgb", "TGLynes"},                 "TG Lynes"},
        {{"woodies"},                         "Woodies"}
    },

    Source = SP_V7_Files,

    #"Filtered Rows" =
        Table.SelectRows(
            Source,
            each [Name] = "Host Insights - System Information_v7.csv"
        ),

    #"Filtered Hidden Files1" =
        Table.SelectRows(
            #"Filtered Rows",
            each [Attributes]?[Hidden]? <> true
        ),

    #"Invoke Custom Function1" =
        Table.AddColumn(
            #"Filtered Hidden Files1",
            "Transform File (17)",
            each #"Transform File (17)"([Content])
        ),

    #"Renamed Columns1" =
        Table.RenameColumns(
            #"Invoke Custom Function1",
            {"Name", "Source.Name"}
        ),

    #"Removed Other Columns1" =
        Table.SelectColumns(
            #"Renamed Columns1",
            {"Source.Name", "Transform File (17)"}
        ),

    #"Expanded Table Column1" =
        Table.ExpandTableColumn(
            #"Removed Other Columns1",
            "Transform File (17)",
            Table.ColumnNames(#"Transform File (17)"(#"Sample File (17)"))
        ),

    #"Add CleanName" =
        Table.AddColumn(
            #"Expanded Table Column1",
            "CleanName",
            each Text.Upper([endpoint_name])
        ),

    #"Removed Columns" =
        Table.RemoveColumns(
            #"Add CleanName",
            {"Source.Name"}
        ),

    #"Add Business" =
        Table.AddColumn(
            #"Removed Columns",
            "Business",
            each
                let
                    Tags = [endpoint_tags_all],

                    Match = List.First(
                        List.Select(
                            BusinessMap,
                            (mapping) =>
                                List.AnyTrue(
                                    List.Transform(
                                        mapping{0},
                                        (tag) =>
                                            Text.Contains(
                                                Tags,
                                                tag,
                                                Comparer.OrdinalIgnoreCase
                                            )
                                    )
                                )
                        ),
                        null
                    )
                in
                    if Match = null
                    then "Unallocated"
                    else Match{1}
        ),
  #"Merged queries" = Table.NestedJoin(#"Add Business", {"Business"}, BusinessShortCodes, {"Business"}, "BusinessShortCodes", JoinKind.LeftOuter),
  #"Expanded BusinessShortCodes" = Table.ExpandTableColumn(#"Merged queries", "BusinessShortCodes", {"ShortCode"}, {"ShortCode"}),
#"Added custom" =
    Table.AddColumn(
        #"Expanded BusinessShortCodes",
        "Key",
        each
            if [ShortCode] = null then
                "UNKNOWN-" & [CleanName]
            else
                Text.Upper([ShortCode]) & "-" & Text.Upper([CleanName]),
        type text
    ),

/*
Prefer populated and more descriptive OS captions when duplicate
inventory records exist for the same business-qualified device Key.
*/
#"Added OS Caption Priority" =
    Table.AddColumn(
        #"Added custom",
        "OSCaptionPriority",
        each
            if [os_caption] = null
                or Text.Trim(Text.From([os_caption])) = ""
            then
                -1
            else
                Text.Length(Text.Trim(Text.From([os_caption]))),
        Int64.Type
    ),
#"Sorted for Deduplication" =
    Table.Sort(
        #"Added OS Caption Priority",
        {
            {"Key", Order.Ascending},
            {"OSCaptionPriority", Order.Descending},
            {"os_caption", Order.Ascending}
        }
    ),

#"Buffered for Deduplication" =
    Table.Buffer(#"Sorted for Deduplication"),

#"Removed Duplicate Keys" =
    Table.Distinct(
        #"Buffered for Deduplication",
        {"Key"}
    ),

#"Removed OS Caption Priority" =
    Table.RemoveColumns(
        #"Removed Duplicate Keys",
        {"OSCaptionPriority"}
    )

in
    #"Removed OS Caption Priority"

// Illumio_Workloads
let
	BusinessMap = {
    {{"grafman", "cpi"},                  "CPI"},
    {{"gmroi", "chadwicks", "inhouse"},   "Chadwicks"},
    {{"graftonho", "grafho"},             "Grafton Head Office"},
    {{"test", "grafton"},                 "Group Shared Services"},
    {{"ikh"},                             "IKH"},
    {{"woerden", "isero"},                "Isero"},
    {{"leyland"},                         "Leyland SDM"},
    {{"gmni", "macblair"},                "Macblair"},
    {{"mercaluz"},                        "Mercaluz"},
    {{"polvo"},                           "Polvo"},
    {{"salvador escoda"},                  "Salvador Escoda"},
    {{"selco"},                           "Selco"},
    {{"stairbox"},                        "Stairbox"},
    {{"gmgb", "TGLynes"},                 "TG Lynes"},
    {{"woodies"},                         "Woodies"}
    },
    
    Source = SP_V7_Files,
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "workloader-wkld-export_v7.csv")),
    #"Filtered Hidden Files1" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    #"Invoke Custom Function1" = Table.AddColumn(#"Filtered Hidden Files1", "Transform File (18)", each #"Transform File (18)"([Content])),
    #"Renamed Columns1" = Table.RenameColumns(#"Invoke Custom Function1", {"Name", "Source.Name"}),
    #"Removed Other Columns1" = Table.SelectColumns(#"Renamed Columns1", {"Source.Name", "Transform File (18)"}),
    #"Expanded Table Column1" = Table.ExpandTableColumn(#"Removed Other Columns1", "Transform File (18)", Table.ColumnNames(#"Transform File (18)"(#"Sample File (18)"))),
    #"Changed Type" = Table.TransformColumnTypes(#"Expanded Table Column1",{{"Source.Name", type text}, {"hostname", type text}, {"name", type text}, {"interfaces", type text}, {"public_ip", type text}, {"distinguished_name", type any}, {"ip_with_default_gw", type text}, {"netmask_of_ip_with_def_gw", type text}, {"default_gw", type text}, {"default_gw_network", type text}, {"href", type text}, {"BU", type text}, {"Operating System", type text}, {"app", type text}, {"env", type text}, {"loc", type text}, {"role", type text}, {"description", type text}, {"enforcement", type text}, {"online", type logical}, {"agent_status", type text}, {"security_policy_sync_state", type text}, {"security_policy_applied_at", type text}, {"security_policy_received_at", type text}, {"security_policy_refresh_at", type text}, {"last_heartbeat_on", type text}, {"hours_since_last_heartbeat", type text}, {"os_id", type text}, {"os_detail", type text}, {"ransomware_exposure", type text}, {"protection_coverage_score", Percentage.Type}, {"ven_href", type text}, {"agent_version", type text}, {"agent_id", type text}, {"active_pce_fqdn", type text}, {"service_provider", type text}, {"data_center", type text}, {"data_center_zone", type any}, {"cloud_instance_id", type text}, {"created_at", type datetime}, {"agent_health", type text}, {"visibility", type text}, {"spn", type any}, {"managed", type logical}, {"external_data_set", type any}, {"external_data_reference", type any}}),
    #"Filter unmanaged and blank" = Table.SelectRows(#"Changed Type", each not Text.Contains([agent_status], "unmanaged") and [agent_status] <> ""),
    #"Added Custom" = Table.AddColumn(#"Filter unmanaged and blank", "Clean Name", each Text.Upper([hostname])),
    #"Reordered Columns" = Table.ReorderColumns(#"Added Custom",{"Clean Name", "hostname", "name", "interfaces", "public_ip", "distinguished_name", "ip_with_default_gw", "netmask_of_ip_with_def_gw", "default_gw", "default_gw_network", "href", "BU", "Operating System", "app", "env", "loc", "role", "description", "enforcement", "online", "agent_status", "security_policy_sync_state", "security_policy_applied_at", "security_policy_received_at", "security_policy_refresh_at", "last_heartbeat_on", "hours_since_last_heartbeat", "os_id", "os_detail", "ransomware_exposure", "protection_coverage_score", "ven_href", "agent_version", "agent_id", "active_pce_fqdn", "service_provider", "data_center", "data_center_zone", "cloud_instance_id", "created_at", "agent_health", "visibility", "spn", "managed", "external_data_set", "external_data_reference"}),
    #"Trimmed Text" = Table.TransformColumns(#"Reordered Columns",{{"Clean Name", Text.Trim, type text}}),
    #"Cleaned Text" = Table.TransformColumns(#"Trimmed Text",{{"Clean Name", Text.Clean, type text}}),
    #"Renamed Columns" = Table.RenameColumns(#"Cleaned Text",{{"Clean Name", "CleanName"}}),
  Custom = Table.AddColumn(
            #"Renamed Columns",
            "Business",
            each
                let
                    Tags = [BU],

                    Match = List.First(
                        List.Select(
                            BusinessMap,
                            (mapping) =>
                                List.AnyTrue(
                                    List.Transform(
                                        mapping{0},
                                        (tag) =>
                                            Text.Contains(
                                                Tags,
                                                tag,
                                                Comparer.OrdinalIgnoreCase
                                            )
                                    )
                                )
                        ),
                        null
                    )
                in
                    if Match = null
                    then "Unallocated"
                    else Match{1}
        ),
  #"Merged queries" = Table.NestedJoin(Custom, {"Business"}, BusinessShortCodes, {"Business"}, "BusinessShortCodes", JoinKind.LeftOuter),
  #"Expanded BusinessShortCodes" = Table.ExpandTableColumn(#"Merged queries", "BusinessShortCodes", {"ShortCode"}, {"ShortCode"}),
  #"Added custom 1" = Table.AddColumn(#"Expanded BusinessShortCodes", "Key", each
    if [ShortCode] = null then
        "UNKNOWN-" & Text.Upper([CleanName] ?? "")
    else
        Text.Upper([ShortCode]) & "-" & Text.Upper([CleanName] ?? "")),
  #"Changed column type" = Table.TransformColumnTypes( #"Added custom 1", {{"last_heartbeat_on", type datetime}}),
      // Prefer the current working VEN when more than one Illumio
    // workload exists for the same business-qualified device.
    #"Added Agent Priority" =
        Table.AddColumn(
            #"Changed column type",
            "AgentPriority",
            each
                if Text.Lower([agent_status] ?? "") = "active" then 1
                else 0,
            Int64.Type
        ),

    #"Sorted for Deduplication" =
        Table.Sort(
            #"Added Agent Priority",
            {
                {"Key", Order.Ascending},
                {"AgentPriority", Order.Descending},
                {"last_heartbeat_on", Order.Descending},
                {"created_at", Order.Descending}
            }
        ),

    #"Buffered for Deduplication" =
        Table.Buffer(#"Sorted for Deduplication"),

    #"Removed Duplicate Keys" =
        Table.Distinct(
            #"Buffered for Deduplication",
            {"Key"}
        ),

    #"Removed Agent Priority" =
        Table.RemoveColumns(
            #"Removed Duplicate Keys",
            {"AgentPriority"}
        ),
  #"Kept duplicates" = let columnNames = {"Source.Name"}, addCount = Table.Group(#"Removed Agent Priority", columnNames, {"Count", Table.RowCount, type number}), selectDuplicates = Table.SelectRows(addCount, each [Count] > 1), removeCount = Table.RemoveColumns(selectDuplicates, "Count") in Table.Join(#"Removed Agent Priority", columnNames, removeCount, columnNames, JoinKind.Inner)

in
    #"Kept duplicates"

// XDR Column Map
let
    Source = SP_V7_Files,
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "XDR Column Map_v7.csv")),
    #"Filtered Hidden Files1" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    #"Invoke Custom Function1" = Table.AddColumn(#"Filtered Hidden Files1", "Transform File (19)", each #"Transform File (19)"([Content])),
    #"Renamed Columns1" = Table.RenameColumns(#"Invoke Custom Function1", {"Name", "Source.Name"}),
    #"Removed Other Columns1" = Table.SelectColumns(#"Renamed Columns1", {"Source.Name", "Transform File (19)"}),
    #"Expanded Table Column1" = Table.ExpandTableColumn(#"Removed Other Columns1", "Transform File (19)", Table.ColumnNames(#"Transform File (19)"(#"Sample File (19)"))),
    #"Changed Type" = Table.TransformColumnTypes(#"Expanded Table Column1",{{"Source.Name", type text}, {"Column1", type text}, {"Column2", type text}}),
    #"Removed Columns" = Table.RemoveColumns(#"Changed Type",{"Source.Name"}),
    #"Promoted Headers" = Table.PromoteHeaders(#"Removed Columns", [PromoteAllScalars=true]),
    Custom1 = Table.ToColumns(Table.Transpose(#"Promoted Headers"))
in
    Custom1

// XDR Endpoint Details
let
    Source = SP_V7_Files,
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "XDR Endpoints - Group_v7.csv")),
    #"Filtered Hidden Files1" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    #"Renamed Columns1" = Table.RenameColumns(#"Filtered Hidden Files1", {"Name", "Source.Name"}),
    #"Removed Other Columns" = Table.SelectColumns(#"Renamed Columns1",{"Content", "Source.Name"}),
    #"Filtered Hidden Files2" = Table.SelectRows(#"Removed Other Columns", each [Attributes]?[Hidden]? <> true),
    #"Invoke Custom Function1" = Table.AddColumn(#"Filtered Hidden Files2", "Transform File (3)", each #"Transform File (3)"([Content])),
    #"Removed Other Columns1" = Table.SelectColumns(#"Invoke Custom Function1", {"Transform File (3)"}),
    #"Expanded Table Column1" = Table.ExpandTableColumn(#"Removed Other Columns1", "Transform File (3)", Table.ColumnNames(#"Transform File (3)"(#"Sample File (3)"))),
    #"Changed Type1" = Table.TransformColumnTypes(#"Expanded Table Column1",{{"endpoint_name", type text}, {"isolation_date", type any}, {"operating_system", type text}, {"agent_version", type text}, {"operational_status_description", type text}, {"operational_status_details", type text}, {"mac_address", type text}, {"network_interface", type text}, {"os_version", type text}, {"kernel_version", type text}, {"product_name", type any}, {"golden_image_id", type any}, {"ip_address", type text}, {"ipv6_address", type text}, {"user", type text}, {"domain", type text}, {"endpoint_alias", type text}, {"last_seen", type datetime}, {"content_version", type text}, {"content_release_timestamp", type datetime}, {"last_content_update_time", type datetime}, {"assigned_prevention_policy", type text}, {"assigned_extensions_policy", type text}, {"group_names", type text}, {"tags", type text}, {"active_directory", type text}, {"content_rollout_delay_days_", Int64.Type}, {"proxy", type any}, {"last_used_proxy", type any}, {"last_used_proxy_port", type any}, {"last_origin_ip", type text}, {"last_origin_ipv6", type any}, {"installation_package", type text}, {"endpoint_id", type text}, {"manual_protection_pause", type text}, {"install_date", type datetime}, {"first_seen", type datetime}, {"last_successful_scan", type datetime}, {"mobile_id", type any}, {"last_upgrade_status", type text}, {"last_upgrade_status_time", type datetime}, {"last_upgrade_failure_reason", type text}, {"last_upgrade_source", type text}, {"cloud_license", Int64.Type}, {"cloud_id", type text}, {"cloud_info", type text}, {"last_triage", type any}, {"is_forensics_enabled", type logical}, {"version_type", Int64.Type}, {"supported_version", Int64.Type}, {"token_hash", type text}, {"linux_operation_mode", type text}, {"managed_device", type any}, {"system_uptime", type any}, {"backup_management", type text}, {"last_certificate_enforcement_fallback", type datetime}, {"cluster_name", type any}, {"cloud_provider", type text}, {"cloud_region", type text}, {"account_id", type text}, {"cloud_instance_id", type text}, {"serverless_function_info", type any}, {"tas_metadata", type any}, {"android_id", type any}, {"cloud_provider_account_id", type any}, {"dlp_extension_status", type any}, {"bit_version", type any}, {"supervised_device", type any}, {"dlp_status", type any}, {"is_cloud_agent", type text}, {"platform", type text}, {"scan_status", type text}, {"architecture", type text}, {"endpoint_type", type text}, {"host_insights", type text}, {"content_status", type text}, {"is_edr_enabled", type text}, {"endpoint_status", type text}, {"network_location", type text}, {"encryption_status", type text}, {"endpoint_isolated", type text}, {"installation_type", type text}, {"agent_license_type", type text}, {"operational_status", type text}, {"auto_upgrade_status", type text}, {"content_auto_update", type text}, {"disabled_capabilities", type text}}),
    #"Added Custom" = Table.AddColumn(#"Changed Type1", "Source.Name", each "XDR Endpoints - Group_v7.csv"),
    #"Change Headers using XDR Map" = Table.RenameColumns(#"Added Custom",#"XDR Column Map"),
  #"Make Value in endpoint type friendly" = // This query just rmeoves TYPE_ from the value and makes the type proper case to make iot easier to read.
Table.TransformColumns( #"Change Headers using XDR Map", {{"Endpoint Type", each Text.Proper(Text.AfterDelimiter(_, "TYPE_")), type text}}) 
in
    #"Make Value in endpoint type friendly"

// Tenable_Agents
let
    Source = SP_V7_Files,
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "agents_v7.json")),
    #"Filtered Hidden Files2" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    #"Invoke Custom Function2" = Table.AddColumn(#"Filtered Hidden Files2", "Transform File (2)", each #"Transform File (2)"([Content])),
    #"Renamed Columns2" = Table.RenameColumns(#"Invoke Custom Function2", {"Name", "Source.Name"}),
    #"Removed Other Columns2" = Table.SelectColumns(#"Renamed Columns2", {"Source.Name", "Transform File (2)"}),
    #"Expanded Table Column2" = Table.ExpandTableColumn(#"Removed Other Columns2", "Transform File (2)", Table.ColumnNames(#"Transform File (2)"(#"Sample File (2)"))),
    #"Changed Type2" = Table.TransformColumnTypes(#"Expanded Table Column2",{{"Source.Name", type text}, {"id", Int64.Type}, {"uuid", type text}, {"name", type text}, {"platform", type text}, {"distro", type text}, {"ip", type text}, {"last_scanned", Int64.Type}, {"plugin_feed_id", Int64.Type}, {"core_build", Int64.Type}, {"core_version", type text}, {"linked_on", Int64.Type}, {"last_connect", Int64.Type}, {"status", type text}, {"groups", type any}, {"supports_remote_logs", type logical}, {"network_uuid", type text}, {"network_name", type text}, {"profile_uuid", type text}, {"profile_name", type text}, {"supports_remote_settings", type logical}, {"asset_uuid", type text}, {"health", Int64.Type}, {"health_state_name", type text}, {"safe_mode", Int64.Type}, {"last_safe_mode", Int64.Type}, {"fredi_status", type logical}, {"runtime_scanning_health", Int64.Type}, {"nessus_scanning_health", Int64.Type}}),
    #"Converted Groups to Text" =
    Table.TransformColumns(
        #"Changed Type2",
        {
            {
                "groups",
                each
                    if _ = null then
                        null
                    else
                        Text.Combine(
                            List.RemoveNulls(
                                List.Transform(
                                    _,
                                    each
                                        try Text.From(Record.Field(_, "name"))
                                        otherwise null
                                )
                            ),
                            ", "
                        ),
                type nullable text
            }
        }
    ),

#"Renamed Groups" =
    Table.RenameColumns(
        #"Converted Groups to Text",
        {{"groups", "Agent Groups"}}
    ),

#"Added CleanName" =
    Table.AddColumn(
        #"Renamed Groups",
        "CleanName",
        each Text.Upper([name]),
        type text
    ),
    #"Calculate today - 30 days" = Table.AddColumn(#"Added CleanName", "today_minus_30_days", each Duration.TotalSeconds(DateTime.LocalNow() - #datetime(1970,1,1,0,0,0)) - (60 *60 *24 *30)),
    #"Calculate today - 1 day" = Table.AddColumn(#"Calculate today - 30 days", "last_connect_minus_1_day", each Duration.TotalSeconds(DateTime.LocalNow() - #datetime(1970,1,1,0,0,0)) - (60 *60 *24 *1)),
    #"Set the Agent Compliance" = Table.AddColumn(#"Calculate today - 1 day", "Agent Compliance", 
each if ([last_connect] = null) or ([last_connect] < [today_minus_30_days]) then "Not Compliant"
else "Compliant"),
    #"Set Agent State" = Table.AddColumn(#"Set the Agent Compliance", "Agent State", 
each if [last_connect] = null then "Connection Lost"
else if [status] = "on" then "Connected" 
else if ([status] = "off") and ([last_connect] > [today_minus_30_days]) then "Disconnected" 

else "Connection Lost"),
    #"Reordered Columns" = Table.ReorderColumns(#"Set Agent State",{"id", "uuid", "name", "platform", "distro", "ip", "last_scanned", "plugin_feed_id", "core_build", "core_version", "linked_on", "status", "Agent Groups", "supports_remote_logs", "network_uuid", "network_name", "profile_uuid", "profile_name", "supports_remote_settings", "asset_uuid", "health", "health_state_name", "runtime_scanning_health", "nessus_scanning_health", "last_connect", "today_minus_30_days", "last_connect_minus_1_day", "Agent Compliance", "Agent State"}),
    #"Sorted Rows" = Table.Sort(#"Reordered Columns",{{"Agent State", Order.Descending}}),
    #"Split Column to remove domain from name" = Table.SplitColumn(#"Sorted Rows", "name", Splitter.SplitTextByEachDelimiter({"."}, QuoteStyle.Csv, false), {"name.1", "name.2"}),
    #"Changed Type1" = Table.TransformColumnTypes(#"Split Column to remove domain from name",{{"name.1", type text}, {"name.2", type text}}),
    #"Removed Redundant Columns" = Table.RemoveColumns(#"Changed Type1",{"name.2"}),
    #"Renamed Name Column" = Table.RenameColumns(#"Removed Redundant Columns",{{"name.1", "name"}}),
    #"Add Business Column" = Table.AddColumn(#"Renamed Name Column", "Business", 
each if [Agent Groups] = "Chadwicks" then "Chadwicks" 
else if [Agent Groups] = "CPI" then "CPI" 
else if [Agent Groups] = "Head Office" then "Grafton Head Office" 
else if [Agent Groups] = "HR in HO" then "Grafton Head Office" 
else if [Agent Groups] = "IKH" then "IKH" 
else if [Agent Groups] = "Isero" then "Isero" 
else if [Agent Groups] = "Leyland" then "Leyland SDM" 
else if [Agent Groups] = "Macblair" then "Macblair" 
else if [Agent Groups] = "MFP" then "MFP" 
else if [Agent Groups] = "Polvo" then "Polvo" 
else if [Agent Groups] = "SalvadorEscoda" then "Salvador Escoda" 
else if [Agent Groups] = "Selco" then "Selco" 
else if [Agent Groups] = "Stairbox" then "Stairbox" 
else if [Agent Groups] = "TG Lynes" then "TG Lynes" 
else if [Agent Groups] = "Woodies" then "Woodies"
else if [Agent Groups] = null then "Unallocated"
else "Other"),
  #"Merged queries" = Table.NestedJoin(#"Add Business Column", {"Business"}, BusinessShortCodes, {"Business"}, "BusinessShortCodes", JoinKind.LeftOuter),
  #"Expanded BusinessShortCodes" = Table.ExpandTableColumn(#"Merged queries", "BusinessShortCodes", {"ShortCode"}, {"ShortCode"}),
  #"Added custom" = Table.AddColumn(#"Expanded BusinessShortCodes", "Key", each if [ShortCode] = null then
    "UNKNOWN-" & [CleanName]
else
    Text.Upper([ShortCode]) & "-" & Text.Upper([CleanName])),
    #"Added Human Last Connect Date" = Table.AddColumn(#"Added custom", "Last_Connect_Date", each if [last_connect] <> null then  #datetime(1970, 1, 1, 0, 0, 0) + #duration(0, 0, 0, Number.From([last_connect])) else ""),
    #"Added Human Last Scan Date" =
    Table.AddColumn(
        #"Added Human Last Connect Date",
        "Last_Scan_Date",
        each
            if [last_scanned] <> null then
                #datetime(1970, 1, 1, 0, 0, 0)
                + #duration(
                    0,
                    0,
                    0,
                    Number.From([last_scanned])
                )
            else
                null,
        type nullable datetime
    ),
    #"Changed Type" = Table.TransformColumnTypes(#"Added Human Last Scan Date",{{"Last_Connect_Date", type datetime}}),
    #"Surface Safe Mode state" = Table.AddColumn(#"Changed Type", "Safe Mode Verbose", each if [safe_mode] = 1 then "Safe Mode" else if [safe_mode] = 0 then "Normal" else "Unknown"),
    #"Reordered Columns1" = Table.ReorderColumns(#"Surface Safe Mode state",{"Source.Name", "id", "uuid", "name", "platform", "distro", "ip", "last_scanned", "plugin_feed_id", "core_build", "core_version", "linked_on", "status", "Agent Groups", "supports_remote_logs", "network_uuid", "network_name", "profile_uuid", "profile_name", "supports_remote_settings", "asset_uuid", "health", "health_state_name", "runtime_scanning_health", "last_safe_mode", "fredi_status", "nessus_scanning_health", "last_connect", "today_minus_30_days", "last_connect_minus_1_day", "Agent Compliance", "Agent State", "Business", "Last_Connect_Date", "Safe Mode Verbose", "safe_mode"}),
    #"Sorted Rows1" = Table.Sort(#"Reordered Columns1",{{"last_connect", Order.Descending}}),
    // ============================================================
    // TENABLE AGENT DEDUPLICATION
    //
    // Multiple agent UUIDs can exist for the same device following
    // rebuilds/reimages. Select one current agent per Key.
    //
    // Selection priority:
    //   1. Most recent last_connect
    //   2. Health: online > warning > offline > other
    //   3. Most recent linked_on
    //   4. Highest agent id as deterministic final tie-breaker
    // ============================================================

    #"Added Health Priority" =
        Table.AddColumn(
            #"Sorted Rows1",
            "HealthPriority",
            each
                if Text.Lower([health_state_name] ?? "") = "online" then 3
                else if Text.Lower([health_state_name] ?? "") = "warning" then 2
                else if Text.Lower([health_state_name] ?? "") = "offline" then 1
                else 0,
            Int64.Type
        ),

    #"Sorted for Deduplication" =
        Table.Sort(
            #"Added Health Priority",
            {
                {"Key", Order.Ascending},
                {"last_connect", Order.Descending},
                {"HealthPriority", Order.Descending},
                {"linked_on", Order.Descending},
                {"id", Order.Descending}
            }
        ),

    // Preserve the deliberate ordering before Table.Distinct
    #"Buffered for Deduplication" =
        Table.Buffer(
            #"Sorted for Deduplication"
        ),

    // Keep exactly one Tenable agent record per Key
    #"Removed Duplicate Keys" =
        Table.Distinct(
            #"Buffered for Deduplication",
            {"Key"}
        ),

    // Helper column is no longer required
    #"Removed Health Priority" =
        Table.RemoveColumns(
            #"Removed Duplicate Keys",
            {"HealthPriority"}
        )

in
    #"Removed Health Priority"

// EntraJoined
let
    Source = SP_V7_Files,
    #"Filtered Rows" = Table.SelectRows(Source, each ([Name] = "EntraJoined_v7.csv")),
    #"Filtered Hidden Files1" = Table.SelectRows(#"Filtered Rows", each [Attributes]?[Hidden]? <> true),
    #"Invoke Custom Function1" = Table.AddColumn(#"Filtered Hidden Files1", "Transform File (22)", each #"Transform File (22)"([Content])),
    #"Renamed Columns1" = Table.RenameColumns(#"Invoke Custom Function1", {"Name", "Source.Name"}),
    #"Removed Other Columns1" = Table.SelectColumns(#"Renamed Columns1", {"Source.Name", "Transform File (22)"}),
    #"Expanded Table Column1" = Table.ExpandTableColumn(#"Removed Other Columns1", "Transform File (22)", Table.ColumnNames(#"Transform File (22)"(#"Sample File (22)"))),
    #"Replace null values in Password Expiry" = Table.ReplaceValue(#"Expanded Table Column1","",#datetime(1601, 1, 1, 0, 0, 0),Replacer.ReplaceValue,{"PasswordExpirationDate"}),
    #"Replace null values in Last Logon" = Table.ReplaceValue(#"Replace null values in Password Expiry","",#datetime(1601, 1, 1, 0, 0, 0),Replacer.ReplaceValue,{"LastLogonDate"}),
    #"Changed Type" = Table.TransformColumnTypes(#"Replace null values in Last Logon",{{"Source.Name", type text}, {"Operating System", type text}, {"LastLogonDate", type datetime}, {"PasswordExpirationDate", type datetime}, {"Device ID", type text}, {"Device Enrollment Type", type text}, {"Device Name", type text}, {"Enabled", type logical}, {"OS Version", type text}, {"Business", type text}}),
    #"Changed Type1" = Table.TransformColumnTypes(#"Changed Type",{{"PasswordExpirationDate", type date}})
//This has to be done in two steps.
//Step one change text to datetime
//step two change datetime to date
// I couldn't make it work any other way

//This has to be done in two steps.
//Step one change text to datetime
//step two change datetime to date
// I couldn't make it work any other way
,
    #"Calculate LAPS status" = Table.AddColumn(#"Changed Type1", "Password", each if ([PasswordExpirationDate] < Date.AddDays(Date.From(DateTime.FixedLocalNow()), -30 ) ) then "" else "Password Found"),
    #"Create Clean Name" = Table.AddColumn(
/* Add a column CleanName, this is used as a clean name field across all tables. */
#"Calculate LAPS status", "CleanName", each Text.Upper([Device Name])),
#"Move Clean Name to start" = Table.ReorderColumns(#"Create Clean Name",{"CleanName", "Device ID", "OS Version", "Device Enrollment Type", "Business", "Operating System", "Device Name", "PasswordExpirationDate", "LastLogonDate", "Password"}),
#"Sorted Rows" = Table.Sort(#"Move Clean Name to start",{{"LastLogonDate", Order.Ascending}}),
 #"Merged queries" =
    Table.NestedJoin(
        #"Move Clean Name to start",
        {"Business"},
        BusinessShortCodes,
        {"Business"},
        "BusinessShortCodes",
        JoinKind.LeftOuter
    ),

#"Expanded BusinessShortCodes" =
    Table.ExpandTableColumn(
        #"Merged queries",
        "BusinessShortCodes",
        {"ShortCode"},
        {"ShortCode"}
    ),
/* Add a column key, this is used as a unique key field across all tables. */
#"Added Key" =
    Table.AddColumn(
        #"Expanded BusinessShortCodes",
        "Key",
        each
            if [ShortCode] = null then
                "UNKNOWN-" & [CleanName]
            else
                Text.Upper([ShortCode]) & "-" & Text.Upper([CleanName]),
        type text
    ),

/*
Retain the most recently active Entra record when multiple records
produce the same business-qualified Key.
*/
#"Sorted by Latest Logon" =
    Table.Sort(
        #"Added Key",
        {{"LastLogonDate", Order.Descending}}
    ),

#"Buffered Entra Lookup" =
    Table.Buffer(#"Sorted by Latest Logon"),

#"Removed Duplicate Keys" =
    Table.Distinct(
        #"Buffered Entra Lookup",
        {"Key"}
    )

in
    #"Removed Duplicate Keys"

// BusinessShortCodes
let
  Source = Table.FromRows(Json.Document(Binary.Decompress(Binary.FromText("LY/dboMwDEZfJeK6T9EfBTQQqGnVaRUXbmJU1CieAqXrnn622U2ic+w4n6/XYtdVxUbPfsN0h/Aa/WMSZ1XZDMNMyZQIwbTDMHrkYtlqsQF/izBmNs1WjcPoidEdauWTNfU7oQw82VVdiMKo5rJ3aqqPkklOpQmzjKjcUbmjuAh37fq+xneEFIzbN2xrufRniAsEyuYweQqgGdaQmD3E56+E3H2tvTOHvtGPNG0///ek57dxd8jIozEvvKhktMdO6+cEMZKHGQPbc3okeqWi7/8A", BinaryEncoding.Base64), Compression.Deflate)), let _t = ((type nullable text) meta [Serialized.Text = true]) in type table [Business = _t, Shortcode = _t]),
  #"Sorted rows" = Table.Sort(Source, {{"Business", Order.Ascending}}),
  #"Renamed columns" = Table.RenameColumns(#"Sorted rows", {{"Shortcode", "ShortCode"}})
in
  #"Renamed columns"

// SP_V7_Files
// SP_V7_Files
let
    // Lists every file under Documents > Compliance Report V7, including Dynamic Files\<Business> and Static Files.
    // SharePoint.Contents opens just this folder tree, instead of SharePoint.Files which lists every file on the whole site.
    // Untick "Enable load" on this query so it is not loaded into the model.
    Site = SharePoint.Contents("https://graftonplc.sharepoint.com/sites/SecurityComplianceReporting", [ApiVersion = 15]),
    ReportFolder = Site{[Name = "Shared Documents"]}[Content]{[Name = "Compliance Report V7"]}[Content],
    // Folder rows hold a table in [Content]; file rows hold the file itself
    ListFiles = (folder as table) as table =>
        let
            Files = Table.SelectRows(folder, each not Value.Is([Content], type table)),
            Subfolders = Table.SelectRows(folder, each Value.Is([Content], type table)),
            FilesInSubfolders = List.Transform(Subfolders[Content], @ListFiles)
        in
            Table.Combine({Files} & FilesInSubfolders),
    AllFiles = ListFiles(ReportFolder),
    #"Filtered Hidden Files" = Table.SelectRows(AllFiles, each [Attributes]?[Hidden]? <> true)
in
    #"Filtered Hidden Files"

