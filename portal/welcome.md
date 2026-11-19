# Volunteer welcome

The message a new volunteer gets when they join, in Discord markdown (no emojis). The bot
loads the `## Message` section and fills PORTAL LINK with the personal link sentence when the
invite works, or with the fallback sentence when it does not. It adds matching `## Notes:`
bodies at APP NOTES, followed by `## Not in the portal yet` for unsupported programs. APP CHOICE
becomes one of the `## Apps:` sections: `Fusion only` when Fusion is the only app it found,
`named` (APPS = their apps in bold) for any other apps it found, plus `Fusion too` when Fusion
is among several, or `generic` when it found none. A resend for someone who already has the
welcome drops the first paragraph (the greeting). TEAM CHANNEL becomes the `## Team channel`
body with CHANNEL LINK set to the channel's full discord.com/channels URL (a DM is outside the
server, so #name won't resolve), or is dropped when the bot has no volunteer channel set.
Keep it in step with "Welcome a new volunteer" in README.md.

## Message

Welcome to the fixtures team, and thank you!

PORTAL LINK

TEAM CHANNEL

APP CHOICE

The portal walks you through every file, one per screen, with the recipe and a drawing. Drop each file on its box when it's done. Start with the **Start here** box: those files help us most right now.

APP NOTES

Keep your own folder of the files too, just in case. The **Team chat** button in the portal (bottom right) goes straight to the agent working on reading the parts. If anything breaks, or a drawing or recipe doesn't make sense, say so there: it's often fixed while you wait, and you'll be told to refresh in a few minutes. The booklet PDF is linked at the top of the portal.

## Team channel

You're in: you now have the **Fixture Maker** role and access to #fixtures-volunteers (CHANNEL LINK), the team's own channel. Post there any time.

## Apps: generic

When it asks for your apps, pick your program and tick each year (or release) you'll make files in, with the exact version of each from Help → About if you have it. Each year is its own set of files with its own progress, so make each set in that year only. No need to do them all at once: finish one, then move to the next.

## Apps: named

When it asks for your apps, pick APPS and tick each year (or release) you'll make files in, with the exact version of each from Help → About if you have it. Each year is its own set of files with its own progress, so make each set in that year only. No need to do them all at once: finish one, then move to the next.

## Apps: Fusion too

For Fusion, which has no years, paste your build from Help → About instead.

## Apps: Fusion only

When it asks for your apps, pick **Fusion** and paste your build from Help → About. Fusion has no years, so all your Fusion files are one set.

## Notes: Inventor

Inventor files are checked in seconds when you drop them.

## Notes: Fusion

Fusion parts are checked in seconds when you drop them. The CAM section (M01 to M11) is Fusion only and is checked by hand. Send each design as .f3d or .f3z; M02 also needs its .tools library, and M11 can include an optional .nc, .tap, or .txt export.

## Notes: SolidWorks

The booklet has a SolidWorks section with the matching tool for each step. If a step has no exact match, use the closest tool and add a note when you drop the file.

## Notes: Creo

The booklet has a Creo section with the matching tool for each step. If a step has no exact match, use the closest tool and add a note when you drop the file. Each Creo release is its own set. Creo's numbered saves (p01a.prt.3) are fine: just drop the newest one.

## Notes: CATIA

The booklet has a CATIA section with the matching tool for each step. If a step has no exact match, use the closest tool and add a note when you drop the file. Each CATIA V5 release is its own set: from 3DEXPERIENCE, export each file as a CATIA V5 file (CATPart, or CATProduct for assemblies) to the release you picked, named as the portal shows (P01a.CATPart).

## Notes: NX

NX files are our top ask right now, NX 2412 above all: we have none yet. The booklet has an NX section with the matching tool for each step; if an option differs, add a note when you drop the file. Each NX release is its own set, checked by hand. Start from the Model template in millimetres, save parts and assemblies alike as .prt (P01a.prt, A01a.prt) with component files beside the assembly, and keep the recipe's coordinates as written.

## Notes: Solid Edge

The booklet has a Solid Edge section with the matching tool for each step; if an option differs, add a note when you drop the file. Each year is its own set, checked by hand. Start from templates in millimetres, use ordered (history) modeling so features keep their order, and use the Sheet Metal environment for S recipes. Save parts as .par (P01a.par), sheet-metal parts as .psm (S01a.psm), and assemblies as .asm (A01a.asm), with component files beside the assembly. Choose your year, for example Solid Edge 2026, and keep the recipe's coordinates as written.

## Notes: Alibre

The booklet has an Alibre Design section with the matching tool for each step; if an option differs, add a note when you drop the file. Each release is its own set, checked by hand. Start from templates in millimetres; save parts as .AD_PRT (P01a.AD_PRT), sheet-metal parts as .AD_SMP (S01a.AD_SMP), and assemblies as .AD_ASM (A01a.AD_ASM), with component files beside the assembly. Choose your release, for example Alibre Design 28, and keep the recipe's coordinates as written. Leave out A09: it has no plain named visibility representation. Sheet metal and A08's configurations need an edition that includes them.

## Notes: Onshape

The booklet has an Onshape section with its own recipes, O01 to O09; Onshape has no years, so tick it once and all your Onshape files are one set. Make each recipe as its own document with one Part Studio, in millimetres, named by its ID (O01a). Send each through Dutchman's Onshape option, which makes an .onshape-bundle file, and upload that file to the portal. Never upload or paste your Onshape keys anywhere.

## Not in the portal yet

Some of the programs you listed don't have a section in the portal yet, so pick from the apps it shows. We'll say in the server when more are added.
