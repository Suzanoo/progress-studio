# Platform packaging

[Controlled pilot status](../docs/CONTROLLED_PILOT.md) · [Release checklist](../docs/RELEASE_CHECKLIST.md)

- [Windows x64](windows/README.md) uses a one-folder PyInstaller payload and per-user Inno Setup.
- [Intel Monterey](macos/README.md) uses a PyInstaller application bundle and a read-only disk image.

Keep wheels, builds, evidence and installers outside the source archive. Run the wheel resource check before packaging. Match runtime versions and inputs against the reviewed manifest.
