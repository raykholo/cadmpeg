# Volunteer welcome

The message a new volunteer gets when they join, in Discord markdown (no emojis). The bot
loads the `## Message` section and fills PORTAL LINK with the personal link sentence when the
invite works, or with the fallback sentence when it does not. It adds matching `## Notes:`
bodies at APP NOTES, followed by `## Not in the portal yet` for unsupported programs. APP CHOICE
becomes one of the `## Apps:` sections: `Fusion only` when Fusion is the only app it found,
`named` (APPS = their apps in bold) for any other apps it found, plus `Fusion too` when Fusion
is among several, or `generic` when it found none. A resend for someone who already has the
welcome drops the first paragraph (the greeting).
Keep it in step with "Welcome a new volunteer" in README.md.

## Message

Welcome to the fixtures team, and thank you!

PORTAL LINK

APP CHOICE

The portal walks you through every file, one per screen, with the recipe and a drawing. Drop each file on its box when it's done. Start with the **Start here** box: those files help us most right now.

APP NOTES

Keep your own folder of the files too, just in case. Questions: the Team chat button in the portal, bottom right, or ask in the Dutchman Discord server. The booklet PDF is linked at the top of the portal.

## Apps: generic

When it asks for your apps, pick your program and tick each year (or release) you'll make files in, with the exact version of each from Help → About if you have it. Each year is its own set of files with its own progress, so make each set in that year only. No need to do them all at once: finish one, then move to the next.

## Apps: named

When it asks for your apps, pick APPS and tick each year (or release) you'll make files in, with the exact version of each from Help → About if you have it. Each year is its own set of files with its own progress, so make each set in that year only. No need to do them all at once: finish one, then move to the next.

## Apps: Fusion too

For Fusion, which has no years, paste your build from Help → About instead.

## Apps: Fusion only

When it asks for your apps, pick **Fusion** and paste your build from Help → About. Fusion has no years, so all your Fusion files are one set.

## Notes: Inventor

Each file is checked in seconds when you drop it.

## Notes: Fusion

Each file is checked in seconds when you drop it.

## Notes: SolidWorks

The booklet has a SolidWorks section with the matching tool for each step. If a step has no exact match, use the closest tool and add a note when you drop the file.

## Notes: Creo

The booklet has a Creo section with the matching tool for each step. If a step has no exact match, use the closest tool and add a note when you drop the file. Each Creo release is its own set. Creo's numbered saves (p01a.prt.3) are fine: just drop the newest one.

## Notes: CATIA

The booklet has a CATIA section with the matching tool for each step. If a step has no exact match, use the closest tool and add a note when you drop the file. Each CATIA V5 release is its own set: from 3DEXPERIENCE, export each file as a CATIA V5 file (CATPart, or CATProduct for assemblies) to the release you picked, named as the portal shows (P01a.CATPart).

## Not in the portal yet

Some of the programs you listed don't have a section in the portal yet, so pick from the apps it shows. We'll say in the server when more are added.
