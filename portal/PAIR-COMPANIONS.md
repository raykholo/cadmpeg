# Pair CAM companions (Discord bot API)

All `/api/bot/` requests use the existing `Authorization: Bearer <bot-token>`
header. Disabled bot access and missing/wrong tokens return an empty 404, just
like the existing pairs API. Files inherit the pair's consent and access gates;
uploading companions cannot change consent. These endpoints do not publish files.

## Attach to any existing pair

`POST /api/bot/pairs/{id}/files`, `Content-Type: multipart/form-data`.
Send one or more repeated **file** fields named `companion`. No other fields
are accepted (including consent or Discord identity fields). The authenticated
bot may attach files to pairs from any intake source.

```sh
curl -H "Authorization: Bearer $BOT_TOKEN" \
  -F 'companion=@part__fanuc.nc' -F 'companion=@fanuc.cps' \
  "$PORTAL/api/bot/pairs/123/files"
```

Success: **201 Created**, `Cache-Control: no-store`, JSON:

```json
{
  "pair_id": 123,
  "files": [
    {
      "file": "nc-1",
      "kind": "nc",
      "original_name": "part__fanuc.nc",
      "sha256": "<64 lowercase hexadecimal characters>",
      "size": 1234,
      "created": 1795180000
    }
  ]
}
```

`files` lists **all** CAM companions now on the pair, ordered by kind then
upload order within that kind. `size` is bytes; `created` is Unix seconds.
`file` is the download selector (`nc-1`, `nc-2`, `post-1`, etc.). Uploads append;
repeated names or identical content create separate records. A failed request
keeps none of that request's companion files.

## Include in initial submission

`POST /api/bot/pairs` keeps its existing multipart fields: required `native`
and `discord_user_id`, optional `step`, `consent` (`private` by default or
`cc0`), `note`, `source_program`, `report_id`, `discord_username`, and
`discord_display_name` (and existing drawing file fields). Add repeated
`companion` file fields. A new pair returns **201**; a duplicate native design
returns **200** and attaches the companions to the existing pair. Existing STEP
validation and duplicate behavior remain in effect.

The response remains the existing pair JSON object, with an added `companions`
array using the exact file-record structure above. The same array is included
in `GET /api/bot/pairs/{id}` and each item of `GET /api/bot/pairs`.

## Validation and errors

Extensions are case insensitive: `.nc`, `.tap`, `.txt`, `.ngc`, `.gcode`
produce kind `nc`; `.cps` produces kind `post`. Plain filenames need not follow
the CAM recipe `<ID>__<post>` naming convention. Names must be at most 200 UTF-8
bytes, must not start with a dot, and must not contain path separators, a colon,
control characters, or Unicode line/paragraph separators. Empty files are refused.
The shared upload policy also rejects executable/script signatures even with
an allowed extension. Files are stored as data and never executed.

Limits: **50 MiB per companion**, **100 companions per request**, existing
**5 GiB stored-data quota**, and the existing pair request body cap of
**600 MiB + 16 KiB** (including multipart overhead and native/STEP files).

Authenticated errors are JSON `{"error":"<message>"}`:

- **400**: invalid fields, types, names, empty files, blocked payloads, or quota.
- **404**: missing pair.
- **413**: file or request body exceeds its limit.
- **500**: storage/database failure.

## Viewing and downloads

Owner detail: `/owner/pairs/{id}` (existing owner identity gate).
Volunteer detail: `/me/files/{id}` (session required), with companions also
listed on `/me/files`; personal-link equivalent: `/v/{token}/files/{id}`.
The admin pairs table includes name, kind, size, and download links.

Download selectors work through existing protected routes:
`/owner/pairs/{id}/{file}`, `/me/files/{id}/{file}`,
`/v/{token}/files/{id}/{file}`, `/admin/{token}/pairs/{id}/{file}`, and
`/api/check/pairs/{id}/{file}`. Volunteer downloads verify ownership, including
linked Discord submissions. Downloads are attachments with `no-store` and
`nosniff`. There is no new public download route.

`dataset [HANDLE]` emits one additional JSON line per companion with `pair`,
`volunteer`, inherited `consent`, `kind`, `original_name`, absolute `path`,
`sha256`, `size`, and `created`.
