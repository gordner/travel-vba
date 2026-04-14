# Excel Travel Distance Tool

This project adds a VBA-based Excel tool that uses Azure Maps to calculate:

- driving distance
- normal travel time

It expects your source data to live in an Excel table with columns named:

- `Home`
- `Job Site`

The macro only refreshes rows whose source values changed. It also keeps persistent geocode and route caches on hidden worksheets so repeated addresses and repeated home/job-site pairs do not trigger unnecessary API calls.

## Files

- `vba/TravelDistance.bas` - VBA module to import into your workbook

## What The Macro Adds

When you run `RefreshTravelData`, it will:

1. Find the first Excel table in the workbook containing `Home` and `Job Site`.
2. Add these columns if they do not already exist:
   - `Driving Distance (Miles)`
   - `Aerial Distance (Miles)`
   - `Normal Travel Time (Minutes)`
   - `Route Status`
   - `Route Signature`
   - `Last Route Refresh`
3. Recalculate only rows whose normalized `Home` + `Job Site` pair changed.
4. Store address geocodes on a hidden sheet named `TravelGeocodeCache`.
5. Store route summaries on a hidden sheet named `TravelRouteCache`.

## Azure Maps Setup

This module uses Azure Maps APIs:

- Geocoding API `2025-01-01`
- Route Matrix API `2025-01-01`

Microsoft documents Route v1 as deprecated with retirement scheduled for **March 31, 2028**, so this module uses the newer Route `2025-01-01` API shape instead of the older v1 route endpoint.

### Authentication

The macro looks for your Azure Maps subscription key in this order:

1. Windows environment variable `AZURE_MAPS_KEY`
2. Sheet `TravelConfig`, cell `B1`

If `TravelConfig` does not exist, the macro creates it and labels:

- `A1`: `Azure Maps Key`

Recommended: set `AZURE_MAPS_KEY` in Windows so the key is not stored in the workbook.

## First-Run Checklist

Use this when setting up the workbook for the first time:

1. Create an Azure Maps account if you do not already have one.
2. Copy the Azure Maps `Primary Key`.
3. Store the key in either:
   - Windows environment variable `AZURE_MAPS_KEY`
   - `TravelConfig!B1`
4. Save the workbook as a macro-enabled file: `.xlsm`
5. Format your source data as an Excel table.
6. Confirm the table includes columns named exactly:
   - `Home`
   - `Job Site`
7. Open the VBA editor with `Alt+F11`.
8. Import `vba/TravelDistance.bas`.
9. Return to Excel and run `RefreshTravelData`.
10. Confirm the output columns were added and populated:
   - `Driving Distance (Miles)`
   - `Aerial Distance (Miles)`
   - `Normal Travel Time (Minutes)`
   - `Route Status`
   - `Route Signature`
   - `Last Route Refresh`

## Get An API Key

If you do not already have an Azure Maps account, create one in the Azure portal:

1. Sign in to the Azure portal.
2. Select `Create a resource`.
3. Search for `Azure Maps`.
4. Select `Azure Maps`, then choose `Create`.
5. Pick your Azure `Subscription`.
6. Choose or create a `Resource group`.
7. Enter an account `Name`.
8. Select pricing tier `Gen2`.
9. Accept the terms and create the resource.

After the Azure Maps account is created, get the key:

1. Open the Azure Maps account in the portal.
2. Go to `Settings` > `Authentication`.
3. Copy the `Primary Key`.
4. Paste it into either:
   - Windows environment variable `AZURE_MAPS_KEY`, or
   - `TravelConfig!B1` in the workbook

Microsoft recommends using the primary key for shared-key authentication and keeping the secondary key available for rotation. For this Excel macro, the primary key is the simplest option.

### Security Notes

- Treat the Azure Maps key like a password.
- Prefer storing it in `AZURE_MAPS_KEY` instead of directly in the workbook.
- If the key is ever exposed, regenerate it from `Authentication` in the Azure portal and update Excel with the new value.

## Excel Setup

1. Save your workbook as a macro-enabled workbook: `.xlsm`
2. Make sure your data range is formatted as an Excel table.
3. Confirm the table has columns named exactly:
   - `Home`
   - `Job Site`
4. Open the VBA editor with `Alt+F11`
5. Import `vba/TravelDistance.bas`
6. Run `RefreshTravelData`

## Optional Button

You can add a button in Excel and assign the macro:

- `RefreshTravelData`

That gives you a one-click refresh that only updates changed rows.

## Output Notes

- Distance is written in miles.
- Aerial distance is straight-line distance in miles between the two geocoded points.
- Travel time is written in minutes.
- `Route Status` shows whether the row was refreshed, skipped, or hit an error.
- `Route Signature` stores the normalized source pair used for change detection.

## API Notes

The macro geocodes each address first, then calls Azure Maps Route Matrix for one origin and one destination to retrieve:

- `distanceInMeters`
- `durationInSeconds`

The Excel outputs convert those values to:

- miles
- minutes

## Limitations

- This is a VBA solution for desktop Excel, not Excel Online.
- VBA does not include a native JSON parser, so the module uses focused regex extraction against Azure Maps response payloads.
- If Azure Maps changes response formats materially in the future, the parsing helpers may need adjustment.

## References

- Azure Maps quickstart: create an account and copy the key  
  https://learn.microsoft.com/en-us/azure/azure-maps/quick-demo-map-app
- Azure Maps authentication methods and shared key guidance  
  https://learn.microsoft.com/en-us/azure/azure-maps/azure-maps-authentication
- Azure Maps authentication management and key rotation guidance  
  https://learn.microsoft.com/en-us/azure/azure-maps/how-to-manage-authentication
- Azure Maps authentication best practices  
  https://learn.microsoft.com/en-us/azure/azure-maps/authentication-best-practices
# travel-vba
