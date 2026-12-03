# SOLIDWORKS CAM kit

We use this macro kit to build CAM fixtures in SOLIDWORKS with SOLIDWORKS CAM on Windows. Please use a licensed copy. Save and close your own work first.

Run RUN-ME-FIRST.txt first: read its setup instructions before running either macro.

1. Download all four files into a new folder:
   - [RUN-ME-FIRST.txt](https://fixtures.dutchmancad.xyz/builders/solidworks-cam/RUN-ME-FIRST.txt)
   - [CamApiProbe.bas](https://fixtures.dutchmancad.xyz/builders/solidworks-cam/CamApiProbe.bas)
   - [FixtureBuilder-CAM.bas](https://fixtures.dutchmancad.xyz/builders/solidworks-cam/FixtureBuilder-CAM.bas)
   - [controlled-pairs.json](https://fixtures.dutchmancad.xyz/builders/solidworks-cam/controlled-pairs.json)
2. Follow `RUN-ME-FIRST.txt` to enable SOLIDWORKS CAM and prepare the templates.
3. Import and run `CamApiProbe.bas` as a macro to check the CAM API.
4. Import and run `FixtureBuilder-CAM.bas` as a macro to build the fixtures. Keep `controlled-pairs.json`, the controlled-pair definitions, with the kit.
5. Send the result ZIP to Dutchy in a Discord direct message. We use the logs to investigate any failed recipes.

## More information

- [Kit specification](https://fixtures.dutchmancad.xyz/builders/solidworks-cam/SPEC.md)
- [API coverage and limits](https://fixtures.dutchmancad.xyz/builders/solidworks-cam/API-COVERAGE.md)
