# -*- mode: python -*-

block_cipher = None


a = Analysis(['validar.py'],
             pathex=['C:\\Users\\RafaelO\\papeletas_seleccion\\dist'],
             binaries=[],
             datas=[('plantilla_etiqueta.docx', '.')],
             hiddenimports=[],
             hookspath=[],
             runtime_hooks=[],
             excludes=[],
             win_no_prefer_redirects=False,
             win_private_assemblies=False,
             cipher=block_cipher)
pyz = PYZ(a.pure, a.zipped_data,
             cipher=block_cipher)
exe = EXE(pyz,
          a.scripts,
          a.binaries,
          a.zipfiles,
          a.datas,
          name='Balgres_Admin',
          debug=False,
          strip=False,
          upx=True,
          console=False , icon='icono2.ico')
