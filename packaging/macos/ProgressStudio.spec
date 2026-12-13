from pathlib import Path
from PyInstaller.utils.hooks import collect_data_files

base = Path(SPECPATH)
data = collect_data_files('progress_studio') + collect_data_files('docx', includes=['templates/*'])
a = Analysis([str(base / 'launcher.py')], datas=data, excludes=['pytest'])
pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, [], exclude_binaries=True, name='ProgressStudio', console=False,
          target_arch='x86_64', upx=False)
payload = COLLECT(exe, a.binaries, a.datas, name='ProgressStudio', upx=False)
app = BUNDLE(payload, name='Progress Studio.app', icon=str(base / 'ProgressStudio.icns'),
             bundle_identifier='com.suzanoo.progressstudio',
             info_plist={'CFBundleShortVersionString': '2.4.0', 'CFBundleVersion': '2.4.0',
                         'LSMinimumSystemVersion': '12.7.6', 'NSHighResolutionCapable': True})
