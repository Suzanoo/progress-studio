# Progress Studio 2.4.0 · Controlled pilot

REL-1 and REL-2 were accepted on their respective machines. REL-3 is the combined candidate. Distribution requires separate approval. Use the exact internally identified installer, never a file identified only by its name or version.

| Target | Artifact | Verification |
| --- | --- | --- |
| Windows x64 | `ProgressStudio-Setup-2.4.0.exe` | Rebuild after the shared desktop file changed. Retire the earlier 2.4.0 setup for release selection. |
| Intel Mac, Monterey 12.7.6 | `ProgressStudio-2.4.0-macOS-Intel.dmg` | Preserve the accepted image when runtime, package inputs and approved SHA-256 still match. |

## Installation and recovery

Back up project sessions, linked XML and workbooks together outside the application folder. Close the application first. On Windows run the per-user installer and open from Start. On Mac drag the app from the disk image to Applications, eject the disk and launch from Finder. Keep the prior approved installer or application separately. If replacement fails, close the app and restore the previous application and matching project copies. Avoid saving over the originals in an older version.

This pilot does not provide public publisher trust. Windows may show an unknown publisher. Mac integrity checks do not imply Developer ID signing or notarization. If the OS blocks launch, stop and retain its message. Leave security settings in place. No Apple Silicon or general Office support claim is made.

## Engineering record

Start from the reviewed source manifest and the [packaging notes](../packaging/README.md). Keep the offline locks, platform inventories, native transcripts and final hashes outside the repository. A new executable needs its own isolation, clean-machine and installed-payload evidence. Reuse previous functional evidence only for unchanged behavior. Confirm a saved session and mapping on the installed candidate. Excel recalculation and Word visual inspection are distinct from automated file checks. Record exact OS and Office builds where tested.

[Release checklist](RELEASE_CHECKLIST.md) · [Workbook workflow](USER_WORKFLOW.md)
