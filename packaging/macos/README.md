# Intel Mac · Monterey 12.7.6

Version 2.4.0 uses bundle identifier `com.suzanoo.progressstudio`. The accepted pilot uses ad hoc integrity signing without notarization. The packaging template is staged by engineering in the offline kit. Run **Build-Intel.command from the kit root** only when rebuilding, never from this source directory. The kit root must also contain SHA256SUMS.txt, requirements.lock, wheelhouse, fixtures and packaging/macos. The locked app wheel is specific to this pilot. Regenerate the wheel, lock and manifest together if application inputs change.

The script checks Intel hardware and Aqua Tk, creates an isolated CPython 3.12 environment, verifies the read-only DMG, checks signature and version, scans every Mach-O for Intel support and runs the mounted proof with Thai-named schedule copies. Only after successful detach and a second digest check does it promote the image. Keep build.log, native-files.txt and installer.sha256.

See [pilot installation and recovery](../../docs/CONTROLLED_PILOT.md).
