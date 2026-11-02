# Vehicle Status Change (Samsara Function)

Mirrors TraumaSoft vehicle status into Samsara. Runs as a Samsara Function (handler `function.main`),
reading `GET /ThirdParty/Data/Fleet/Vehicles` from TraumaSoft and matching to Samsara vehicles by VIN.

## Write modes (`samsara.writeMode` in `config.json`)

| Mode | Writes | Reads first |
|---|---|---|
| `Attribute` (current production) | the custom attribute "Asset Status" via `PATCH /fleet/vehicles/{id}` | the attribute on each vehicle |
| `Tag` | membership of the "Out of Service" vehicle tag | the tag |
| `AssetStatus` (new) | Samsara's **maintenance asset status** (Maintenance Settings: Active / In Shop / Out of Service / ...) | **`GET /maintenance/asset-statuses`** (beta) |

In every mode the "In Service (TraumaSoft)" tag is maintained for alert scoping.

### What the beta endpoint adds

`GET /maintenance/asset-statuses` returns, for every asset, the current status (`statusUuid`, name,
category operational/down/disposed), `statusSinceTime`, and `lastChangedBy` (user / apiToken / system).
`AssetStatus` mode uses it to:

- write only when the status actually differs (no per-vehicle PATCH just to re-assert "Active");
- leave alone any status this sync does not manage (`managedStatusNames`, default Active + Out of Service), so
  Idle / On Lease / For Sale / Sold / Scrapped / In Shop set by people are never overwritten;
- optionally respect a recent manual change (`respectManualChangesHours`, default 0 = off): if a person moved a
  truck to a status within that window, TraumaSoft does not override it until the window passes;
- write a comment on each change (`comment` template, placeholders `{traumasoftStatus}`, `{unit}`, `{vin}`).

In `Attribute`/`Tag` mode the same endpoint powers a **read-only drift report** (`assetStatus.reportDrift`,
default true): the log lists matched vehicles whose maintenance status disagrees with TraumaSoft, and the run
summary carries `assetStatusDrift`. Use it to judge the switch before flipping `writeMode`.

### The update call is configurable

Samsara has not published the beta *update* endpoint in the SDK. `samsara.assetStatus.update` holds the
method, path and body used to move an asset into a status, with `{assetId}`, `{statusUuid}` and `{comment}`
substituted. The shipped default follows the field notes on the list endpoint:

```json
"update": { "method": "PATCH", "path": "/maintenance/asset-statuses",
            "body": { "assetId": "{assetId}", "statusUuid": "{statusUuid}", "comment": "{comment}" } }
```

Confirm it against the "[beta] Update asset status" reference page before enabling `AssetStatus` mode. An
empty comment is omitted from the body; a `query` map is supported for endpoints that take the asset id as a
query parameter.

### Status UUIDs

The list endpoint only reveals statuses that at least one asset is currently in. The two managed statuses are
resolved by name from that list; if one is unused on a given run, set `outOfServiceStatusUuid` /
`inServiceStatusUuid` explicitly (copy them from a previous run's log or from any asset's row).

## Rolling it out

1. Deploy this bundle with `writeMode` still `Attribute`. Each run now logs
   `Samsara asset statuses in use: ...` and the drift count. The token needs the **Read Assets** scope.
2. Paste the update endpoint's reference page into the chat / adjust `assetStatus.update` if its shape differs.
3. Run once with the Function parameter `dryRun=true` and `writeMode` set to `AssetStatus`; read the planned changes.
4. Set `writeMode` to `AssetStatus` for real. The attribute writes stop; keep `Attribute` mode available as a fallback.

## Deploying

Zip the contents of this folder (not the folder itself, and without `tests/`) so `function.py` is at the root,
upload it in the Samsara Functions editor, handler `function.main`. Secrets: `TRAUMASOFT_API_KEY`,
`TRAUMASOFT_API_SECRET`, `SAMSARA_API_TOKEN`. Parameters: `dryRun`, `SamsaraFunctionLoggerLevel`.

## Tests

```bash
python -m unittest discover -s samsara_functions/vehicle_status_change/tests
```
