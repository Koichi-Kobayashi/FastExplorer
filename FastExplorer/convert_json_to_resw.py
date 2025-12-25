#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
JSONファイルを.reswファイルに変換するスクリプト
"""
import json
import os
import xml.etree.ElementTree as ET
from xml.dom import minidom

def escape_xml(text):
    """XMLエスケープを行う"""
    if text is None:
        return ""
    text = str(text)
    text = text.replace("&", "&amp;")
    text = text.replace("<", "&lt;")
    text = text.replace(">", "&gt;")
    text = text.replace('"', "&quot;")
    text = text.replace("'", "&apos;")
    # 改行をXML形式に変換
    text = text.replace("\n", "&#xA;")
    return text

def create_resw_file(json_file_path, output_file_path):
    """JSONファイルを.reswファイルに変換"""
    # JSONファイルを読み込む
    with open(json_file_path, 'r', encoding='utf-8') as f:
        data = json.load(f)
    
    # XMLルート要素を作成
    root = ET.Element('root')
    
    # XSDスキーマを追加
    schema = ET.SubElement(root, 'xsd:schema')
    schema.set('id', 'root')
    schema.set('xmlns', '')
    schema.set('xmlns:xsd', 'http://www.w3.org/2001/XMLSchema')
    schema.set('xmlns:msdata', 'urn:schemas-microsoft-com:xml-msdata')
    
    import_elem = ET.SubElement(schema, 'xsd:import')
    import_elem.set('namespace', 'http://www.w3.org/XML/1998/namespace')
    
    element = ET.SubElement(schema, 'xsd:element')
    element.set('name', 'root')
    element.set('msdata:IsDataSet', 'true')
    
    complex_type = ET.SubElement(element, 'xsd:complexType')
    choice = ET.SubElement(complex_type, 'xsd:choice')
    choice.set('maxOccurs', 'unbounded')
    
    # metadata要素の定義
    metadata_elem = ET.SubElement(choice, 'xsd:element')
    metadata_elem.set('name', 'metadata')
    metadata_ct = ET.SubElement(metadata_elem, 'xsd:complexType')
    metadata_seq = ET.SubElement(metadata_ct, 'xsd:sequence')
    metadata_value = ET.SubElement(metadata_seq, 'xsd:element')
    metadata_value.set('name', 'value')
    metadata_value.set('type', 'xsd:string')
    metadata_value.set('minOccurs', '0')
    metadata_attr = ET.SubElement(metadata_ct, 'xsd:attribute')
    metadata_attr.set('name', 'name')
    metadata_attr.set('use', 'required')
    metadata_attr.set('type', 'xsd:string')
    
    # assembly要素の定義
    assembly_elem = ET.SubElement(choice, 'xsd:element')
    assembly_elem.set('name', 'assembly')
    assembly_ct = ET.SubElement(assembly_elem, 'xsd:complexType')
    
    # data要素の定義
    data_elem = ET.SubElement(choice, 'xsd:element')
    data_elem.set('name', 'data')
    data_ct = ET.SubElement(data_elem, 'xsd:complexType')
    data_seq = ET.SubElement(data_ct, 'xsd:sequence')
    data_value = ET.SubElement(data_seq, 'xsd:element')
    data_value.set('name', 'value')
    data_value.set('type', 'xsd:string')
    data_value.set('minOccurs', '0')
    data_value.set('msdata:Ordinal', '1')
    data_comment = ET.SubElement(data_seq, 'xsd:element')
    data_comment.set('name', 'comment')
    data_comment.set('type', 'xsd:string')
    data_comment.set('minOccurs', '0')
    data_comment.set('msdata:Ordinal', '2')
    data_attr = ET.SubElement(data_ct, 'xsd:attribute')
    data_attr.set('name', 'name')
    data_attr.set('type', 'xsd:string')
    data_attr.set('use', 'required')
    data_attr.set('msdata:Ordinal', '1')
    
    # resheader要素の定義
    resheader_elem = ET.SubElement(choice, 'xsd:element')
    resheader_elem.set('name', 'resheader')
    resheader_ct = ET.SubElement(resheader_elem, 'xsd:complexType')
    resheader_seq = ET.SubElement(resheader_ct, 'xsd:sequence')
    resheader_value = ET.SubElement(resheader_seq, 'xsd:element')
    resheader_value.set('name', 'value')
    resheader_value.set('type', 'xsd:string')
    resheader_value.set('minOccurs', '0')
    resheader_value.set('msdata:Ordinal', '1')
    resheader_attr = ET.SubElement(resheader_ct, 'xsd:attribute')
    resheader_attr.set('name', 'name')
    resheader_attr.set('type', 'xsd:string')
    resheader_attr.set('use', 'required')
    
    # resheader要素を追加
    resheaders = [
        ('resmimetype', 'text/microsoft-resx'),
        ('version', '2.0'),
        ('reader', 'System.Resources.ResXResourceReader, System.Windows.Forms, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089'),
        ('writer', 'System.Resources.ResXResourceWriter, System.Windows.Forms, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089')
    ]
    
    for name, value in resheaders:
        resheader = ET.SubElement(root, 'resheader')
        resheader.set('name', name)
        value_elem = ET.SubElement(resheader, 'value')
        value_elem.text = value
    
    # JSONデータをdata要素に変換
    for key, value in sorted(data.items()):
        data_elem = ET.SubElement(root, 'data')
        data_elem.set('name', key)
        data_elem.set('xml:space', 'preserve')
        value_elem = ET.SubElement(data_elem, 'value')
        value_elem.text = escape_xml(value)
    
    # XMLを整形してファイルに書き込む
    xml_str = ET.tostring(root, encoding='utf-8')
    dom = minidom.parseString(xml_str)
    pretty_xml = dom.toprettyxml(indent='  ', encoding='utf-8')
    
    # 出力ディレクトリが存在しない場合は作成
    os.makedirs(os.path.dirname(output_file_path), exist_ok=True)
    
    with open(output_file_path, 'wb') as f:
        f.write(pretty_xml)
    
    print(f"変換完了: {json_file_path} -> {output_file_path}")

def main():
    """メイン処理"""
    base_dir = os.path.dirname(os.path.abspath(__file__))
    lang_dir = os.path.join(base_dir, 'lang')
    strings_dir = os.path.join(base_dir, 'Strings')
    
    # 言語マッピング（JSONファイル名 -> 出力フォルダ名）
    language_mapping = {
        'ja-JP.json': 'ja-JP',
        'en-US.json': 'en-US',
        'de-DE.json': 'de-DE',
        'es-ES.json': 'es-ES',
        'fr-FR.json': 'fr-FR',
        'hi-IN.json': 'hi-IN',
        'ko-KR.json': 'ko-KR',
        'zh-Hans.json': 'zh-Hans'
    }
    
    # 各言語ファイルを変換
    for json_file, lang_folder in language_mapping.items():
        json_path = os.path.join(lang_dir, json_file)
        if os.path.exists(json_path):
            output_path = os.path.join(strings_dir, lang_folder, 'Resources.resw')
            create_resw_file(json_path, output_path)
        else:
            print(f"警告: {json_path} が見つかりません")

if __name__ == '__main__':
    main()

