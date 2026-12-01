# CopyOnedriveDataUsingGraph
This script copies contents of one ODFB library to another ODFB in the same Microsoft 365 tenant. All copying is done using Microsoft Graph copy API.  The uses an Entra ID app registration with certificate/App-Only and reads one or many source and target pairs from a CSV file and runs with built-in protection against SharePoint throttling. 
