#!/usr/bin/env python3
"""Injects the MAWB ribbon tab into an .xlsm.

The recipe that Excel 16 actually honours here (mirrors Microsoft's own
SOLVER.XLAM):  part  customui/customui.xml  (lowercase, 2006 schema) plus the
2006 'ui/extensibility' relationship in _rels/.rels and *no* Content_Types
override for the part.

usage: inject_ribbon2.py <in.xlsm> <out.xlsm>
"""
import sys
import zipfile

RIBBON = '''\ufeff<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui" onLoad="MAWBOnRibbonLoad">
  <ribbon>
    <tabs>
      <tab id="TabMAWB" label="MAWB" insertAfterMso="TabDeveloper">
        <group id="GrpMAWBGen" label="MAWB 產生器">
          <button id="BtnMAWBGen" label="生成 MAWB + PDF" size="large" imageMso="FilePrint"
                  onAction="CainiaoGeneratePrintableMAWB"
                  screentip="Generate MAWB + PDF from the selected flight-plan row"/>
          <button id="BtnMAWBOpen" label="開啟輸出資料夾" size="large" imageMso="FolderOpen"
                  onAction="MAWBOpenOutputFolder"
                  screentip="Open the MAWB xls files folder"/>
        </group>
        <group id="GrpMAWBHelp" label="說明">
          <button id="BtnMAWBHelp" label="使用方式" size="large" imageMso="Help"
                  onAction="MAWBShowHelp"
                  screentip="How to use"/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
'''

REL = ('<Relationship Id="rIdCustomUI" '
       'Type="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" '
       'Target="customui/customui.xml"/>')


def main(src: str, dst: str) -> None:
    with zipfile.ZipFile(src) as zin:
        items = [(info, zin.read(info.filename)) for info in zin.infolist()]

    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info, data in items:
            name = info.filename
            if name.lower().startswith("customui/"):
                continue
            if name == "[Content_Types].xml":
                text = data.decode("utf-8")
                for override in (
                    '<Override PartName="/customUI/customUI14.xml" ContentType="application/vnd.ms-office.customUI+xml"/>',
                    '<Override PartName="/customUI/customUI.xml" ContentType="application/vnd.ms-office.customUI+xml"/>',
                    '<Override PartName="/customui/customui.xml" ContentType="application/vnd.ms-office.customUI+xml"/>',
                ):
                    text = text.replace(override, "")
                data = text.encode("utf-8")
            elif name == "_rels/.rels":
                text = data.decode("utf-8")
                if "ui/extensibility" not in text:
                    text = text.replace("</Relationships>", REL + "</Relationships>")
                data = text.encode("utf-8")
            zout.writestr(info, data)
        zout.writestr("customui/customui.xml", RIBBON.encode("utf-8"))

    print("wrote", dst)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
