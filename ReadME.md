dbcontext.json:
{
  "connectionString": "...",
  "schema": "vas",
  "dbObjects": [ "TR_KREIS", "TR_GEMEINDE", "V_TR_KREIS", "V_TR_ZONEN" ]
}

dotnet run --project DbObjWebMigrator.csproj --

--existierende überschreiben
dotnet run --project DbObjWebMigrator.csproj -- --output publish --force
# Access2WebMigrator
