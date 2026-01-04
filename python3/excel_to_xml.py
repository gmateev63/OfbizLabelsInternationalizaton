import argparse
import openpyxl
from xml.dom.minidom import *

def read_excel(filename):  
    wb = openpyxl.load_workbook(filename)
    
    all_data = []
    for ws_name in wb.sheetnames:
        ws = wb[ws_name]
        row_count = ws.max_row
        dct = {}
        dictg = {}
        for i in range(1,row_count+1):
            i_key = f'A{i}'
            i_val = f'B{i}'
            key = ws[i_key].value
            val = ws[i_val].value
            dct[key] = val   
        dictg['lang'] = ws_name
        dictg['data'] = dct
        all_data.append(dictg)
        
    return all_data

def get_val(dtb,par):
    try:
        val_l = dtb['data'][par]
    except:
        val_l = None

    return val_l

def write_xml(all_data,out_file,debug):  
    root = Document()

    xml = root.createElement('resource') 
    xml.setAttributeNS("xmls", "xmlns:xsi", "http://www.w3.org/2001/XMLSchema-instance")
    xml.setAttributeNS("xmls", "xsi:noNamespaceSchemaLocation","http://ofbiz.apache.org/dtds/ofbiz-properties.xsd")
    
    root.appendChild(xml)

    for dta in all_data: # find 'en 'values
        if dta['lang'] == 'en':
            rows = list(dta['data'].items())
            for row in rows:
                if row[0]!='key':
                    productChild = root.createElement('property')
                    productChild.setAttribute('key', row[0])
                    
                    valElement = root.createElement('value')
                    valElement.setAttribute('xml:lang','en')
                    productChild.appendChild(valElement)
        
                    txtNode = row[1]
                    if debug and debug.upper() == 'D': txtNode += '_'
                    valText = root.createTextNode(txtNode)
                    valElement.appendChild(valText) 
        
                    xml.appendChild(productChild)

                    for dtb in all_data: # non 'en 'values
                        lang = dtb['lang']
                        if lang != 'en':
                            val_l = get_val(dtb,row[0])
                            
                            if debug and debug.upper() == 'D' and not val_l:
                                val_l = txtNode + lang
                            
                            if val_l:
                                valElement = root.createElement('value')
                                valElement.setAttribute('xml:lang',lang)
                                productChild.appendChild(valElement)
                    
                                valText = root.createTextNode(val_l)
                                valElement.appendChild(valText)

    xml_str = root.toprettyxml(indent = "  ",encoding="utf-8").decode() 
    with open(out_file, "w") as f:
        f.write(xml_str)

def main():
    parser = argparse.ArgumentParser(description='Use: python validator command [arguments].')
    parser.add_argument('--infile', help='Excel file input (.xlsx)', required=True)
    parser.add_argument('--outfile', help='XML file output', required=True)
    parser.add_argument('--debug', help='Debug option (D)', required=False)
    
    args = parser.parse_args()
    
    all_data = read_excel(args.infile)
    write_xml(all_data,args.outfile,args.debug)
    
if __name__== "__main__": main()