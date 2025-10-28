from tkinter import*
import openpyxl
from openpyxl import load_workbook
from openpyxl.drawing.image import Image
import os
import easyocr
import cv2
import jaconv
import threading
from xml.etree import cElementTree as ET
from tkinter import ttk,messagebox
from fuzzywuzzy import fuzz
from openpyxl.styles import Font,Alignment


nxt = "\ n"
nxt1 = nxt.replace(' ','')
Count_Nonzero_rows = 0
def Extraction(d):
    Diclength = len(d)
    Bar['value'] = 0
    Img_Folder_list = os.listdir(entry1.get())
    Excel_path = entry2.get()+r'\Report.xlsx'
    for Language in d:
        if Language in Img_Folder_list:
            n = 2
            path = entry1.get()+'\\'+Language                                              #2023\HMI POC\Languages\English      
            Croppedimgpath = path+'\Cropped.png'
            File = os.listdir(path)
            workspace = openpyxl.Workbook()
            if Language in workspace.sheetnames:
                None
            else:
                workspace.create_sheet(Language)
            sheet = workspace.get_sheet_by_name(Language)
            sheet.cell(row=1,column=1).value = 'Id'                                  #string id
            sheet['A1'].font = Font(bold=True,name='Chalkboard',size=12)
            sheet['A1'].alignment = Alignment(horizontal='center')
            sheet.cell(row=1,column=2).value = 'Extracted string'                    #Extracted string
            sheet['B1'].font = Font(bold=True,name='Chalkboard',size=12)
            sheet['B1'].alignment = Alignment(horizontal='center')
            sheet.cell(row=1,column=3).value = 'Source String'                      #Source string
            sheet['C1'].font = Font(bold=True,name='Chalkboard',size=12)
            sheet['C1'].alignment = Alignment(horizontal='center')
            sheet.cell(row=1,column=4).value = 'Similarity'                          #Similarity
            sheet['D1'].font = Font(bold=True,name='Chalkboard',size=12)
            sheet['D1'].alignment = Alignment(horizontal='center')
            sheet.cell(row=1,column=5).value = 'Image'                          #Similarity
            sheet['E1'].font = Font(bold=True,name='Chalkboard',size=12)
            sheet['E1'].alignment = Alignment(horizontal='center')
            workspace.save(Excel_path)
            for files in File:                                               #file: 2023\HMI POC\Languages\English\sample.png   
                string3=""
                string4=""
                imgpath = os.path.join(path,files)
                img = cv2.imread(imgpath)
                crop = img[30:210 , 1:465]
                cv2.imwrite(os.path.join(path , 'Cropped.png'), crop)
                if Language == 'Arabic' or Language == 'Polish' or Language == 'Danish' or Language == 'Swedish' or Language == 'Portuguese':
                    reader = easyocr.Reader([d[Language],'en'],gpu=False)
                    string4 = reader.readtext(Croppedimgpath,detail=0,paragraph=True)
                else:
                    reader = easyocr.Reader([d[Language],'en'],gpu=False)
                    result1 = reader.readtext(Croppedimgpath)
                    for i in range(0,len(result1)):
                        string1 = result1[i][1]
                        if Language == 'Japanese':
                            string1 = jaconv.z2h(string1)
                            string1 = string1.replace('-','ｰ').replace('?','？')
                        elif Language == 'Standard_Chinese':
                            if '?' in string1:
                                string1 = string1.replace(' ?','？')
                        elif Language == 'German':
                            string1 = string1.replace(' .','.')
                        elif Language == 'Korean':
                            string1 = string1.replace('폐','페')
                        elif (Language == 'Bulgarian') or (Language == 'Serbian'):
                            string1 = string1.replace('а_','а.')
                        string2 = string1.strip()
                        string3 = string3+string2+nxt1
                    string4 = string3[:-2:] 
                result2 =''.join(string4)
                Final_String = ''.join([i for i in result2 if not i.isdigit()])
                sheet.cell(row=n,column=2).value = Final_String
                sheet.cell(row=n,column=1).value = files.replace('.png','')
                workspace.save(Excel_path)
                os.remove(Croppedimgpath)
                n=n+1
        Bar['value'] += (200/Diclength)
    messagebox.showinfo('Info','Extraction Completed')

OcrLangCode_Dic = {'Arabic':'ar','Bulgarian':'bg','Croatian':'hr','Standard_Chinese':'ch_sim','NA_English':'en','UK_English':'en','German':'de','French':'fr','Spanish':'es','Thai':'th','Dutch':'nl','Swedish':'sv',
                   'Portuguese':'pt','Norwegian':'no','Japanese':'ja','Russian':'ru','Korean':'ko','Polish':'pl','Romanian':'ro','Serbian':'rs_latin','Slovak':'sk','Slovenian':'sl',
                   'Ukrainian':'uk','Turkish':'tr','Czech':'cs','Danish':'da','Finnish':'fi','Hungarian':'hu','Italian':'it'}
def LangArray():
    if clickedlang.get() == 'All Languages':
        #Extraction(OcrLangCode_Dic)
        t1 = threading.Thread(target=Extraction,args=(OcrLangCode_Dic,))
        t1.start()
    else:
        tempdic = {}
        if clickedlang.get() in OcrLangCode_Dic:
            tempdic = {clickedlang.get():OcrLangCode_Dic[clickedlang.get()]}
            #Extraction(tempdic)
            t1 = threading.Thread(target=Extraction,args=(tempdic,))
            t1.start()
           
def StringImport():
    LangCode = {'ar-rSA':'Arabic','en-rUS':'NA_English','en-rGB':'UK_English','es-rES':'Spanish','de-rDE':'German','nl-rNL':'Dutch','pt-rPT':'Portuguese','sv-rSE':'Swedish','th-rTH':'Thai','zh-rCN':'Standard_Chinese','no-rNO':'Norwegian',
                'ja-rJP':'Japanese','ru-rRU':'Russian','ko-rKR':'Korean','pl-rPL':'Polish','ro-rRO':'Romanian','sr-rCS':'Serbian','sk-rSK':'Slovak','sl-rSI':'Slovenian','uk-rUA':'Ukrainian','tr-rTR':'Turkish',
                'bg-rBG':'Bulgarian','hr-rHR':'Croatian','cs-rCZ':'Czech','da-rDK':'Danish','fi-rFI':'Finnish','fr-rFR':'French','hu-rHU':'Hungarian','it-rIT':'Italian'}
    SoruceString_Folderpath = entry3.get()
    Excel_path = entry2.get()+r'\Report.xlsx'
    wb = openpyxl.load_workbook(Excel_path)
    for stringfiles in os.listdir(SoruceString_Folderpath):   #W:\2023\HMI POC\Sample_translation_recieved\Android\MY24_A3_ar-SA_20230727_IPC-ORG_IQA_R2.xml
        for LangwithCode in LangCode:
            if stringfiles.find(LangwithCode)==-1:
                None
            else:
                stringfile = os.path.join(SoruceString_Folderpath,stringfiles,'strings.xml')
                mytree = ET.parse(stringfile)
                myroot = mytree.getroot()
                if LangCode[LangwithCode] in wb.sheetnames:
                    ws = wb.get_sheet_by_name(LangCode[LangwithCode])
                    #global Count_Nonzero_rows
                    Count_Nonzero_rows = len([row for row in ws if not all([cell.value == None for cell in row])])
                    String_Dict = {}
                    for strings in myroot.findall('string'):                   #Iterate through each strings in the specific xml file
                        string_id = strings.attrib['name']
                        string_Value = strings.text
                        String_Dict[string_id] = string_Value
                    for r in range(2,(Count_Nonzero_rows+1)):
                        if (ws.cell(row=r,column=1).value) in String_Dict:
                            ws.cell(row=r,column=3).value = String_Dict[(ws.cell(row=r,column=1).value)]
                    wb.save(Excel_path)
                    if (LangCode[LangwithCode] == 'Ukrainian') or (LangCode[LangwithCode] == 'Russian') or (LangCode[LangwithCode] == 'Bulgarian'):
                        for i in range(2,(Count_Nonzero_rows+1)):
                            string1 = str(ws.cell(row=i,column=2).value)
                            string1 = string1.replace(nxt1,' ')
                            string2 = str(ws.cell(row=i,column=3).value)
                            string2 = string2.replace(nxt1,' ').replace('–','')
                            string1 = string1.capitalize()
                            Ext_Rus_Words_lst = string1.split()
                            Imp_Rus_Words_lst = string2.split()
                            Inv_Char = ''
                            if len(Ext_Rus_Words_lst) == len(Imp_Rus_Words_lst):
                                for j in range(0,len(Ext_Rus_Words_lst)):
                                    a = ord(Ext_Rus_Words_lst[j][0])
                                    b = ord(Imp_Rus_Words_lst[j][0])
                                    if (a!= b) and ((a-b == 32) or (b-a == 32)): 
                                        Inv_Char = chr(ord(Ext_Rus_Words_lst[j][0])-32)
                                        Ext_Rus_Words_lst[j] = Ext_Rus_Words_lst[j].replace(Ext_Rus_Words_lst[j][0],Inv_Char)
                            Rus_Final_St = ' '.join(Ext_Rus_Words_lst)
                            ws.cell(row=i,column=2).value = Rus_Final_St
                        wb.save(Excel_path)
    messagebox.showinfo('Info','String Imported')

def StringCompare():
    Excel_path = entry2.get()+r'\Report.xlsx'
    wb = openpyxl.load_workbook(Excel_path)
    for sheetnames in wb.sheetnames:
        ws = wb.get_sheet_by_name(sheetnames)
        Count_Nonzero_rows = len([row for row in ws if not all([cell.value == None for cell in row])])
        #global Count_Nonzero_rows
        for j in range(2,(Count_Nonzero_rows+1)):
            Raw_Extracted_String = str(ws.cell(row=j,column=2).value)
            Raw_Source_String = str(ws.cell(row=j,column=3).value)
            Extracted_String,Source_String = Raw_Extracted_String.replace(nxt1,' '),Raw_Source_String.replace(nxt1,' ')
            Accuracy = fuzz.ratio(Extracted_String,Source_String)
            ws.cell(row=j,column=4).value = Accuracy
            if(Accuracy < 100):
                '''lang_path = os.path.join(entry1.get(),sheetnames)      #image insertion
                Img_Folder_list = os.listdir(lang_path)
                image_path = os.path.join(lang_path,Img_Folder_list[j-2])
                img_read  = cv2.imread(image_path)
                img_resized = cv2.resize(img_read,(300,200))
                cv2.imwrite(os.path.join(lang_path,'Resized.png'), img_resized)
                img = Image(lang_path+r'\Resized.png')
                #wb = openpyxl.load_workbook(entry2.get())
                #ws = wb.create_sheet(language)
                ws.row_dimensions[j].height = 150
                ws.column_dimensions['E'].width = 42
                ws.add_image(img,'E'+str(j))
                wb.save(entry2.get())
                os.remove(lang_path+r'\Resized.png')'''
                lang_path = os.path.join(entry1.get(),sheetnames)       #image link insertion
                Img_Folder_list = os.listdir(lang_path)
                image_path = os.path.join(lang_path,Img_Folder_list[j-2])
                ws.cell(row=j,column=5).hyperlink = image_path
                ws.cell(row=j,column=5).font = Font(name='Chalkboard',color='327CBD')
            wb.save(Excel_path)
    messagebox.showinfo('Info','Completed')
    window.destroy()
                         
######################################   USER INTERFACE   ######################################

window = Tk(className=" String Checker")
window.geometry('550x370')

Langlist = ['Select','All Languages','NA_English','UK_English','Bulgarian','German', 'Italian', 'Swedish', 'French', 'Spanish', 'Dutch', 'Portuguese', 
'Norwegian','Croatian','Czech','Finnish','Russian','Danish', 'Japanese', 'Arabic', 'Standard_Chinese','Polish', 'Turkish', 'Korean','Hungarian','Thai'
'Romanian','Serbian','Slovak','Slovenian','Ukrainian']

clickedlang = StringVar()
clickedlang.set(Langlist[0])
options = OptionMenu(window,clickedlang,*Langlist)
options.config(text='Select')
options.pack(side=RIGHT)
options.place(x=430,y=20)

submit1 = Button(window,text=' Extract ',command=LangArray,height=4,border=5)
submit1.pack(side=RIGHT)
submit1.place(x=440,y=60)
submit2 = Button(window,text=' Import ',command=StringImport,height=4,border=5)
submit2.pack()
submit2.place(x=440,y=200)
submit3 = Button(window,text=' Compare ',command=StringCompare,height=2,width=10,border=5)
submit3.pack()
submit3.place(x=185,y=295)

separator = ttk.Separator(window, orient='horizontal')
separator.place(x=0,y=185,width=550,height=5)
Bar = ttk.Progressbar(window,orient='horizontal',length=200,mode='determinate')
Bar.place(x=130,y=150)

entry1 = Entry()
entry1.config(font='Calibri',width=50,borderwidth=5,textvariable='enter')
entry1.pack()
entry1.place(x=10,y=10)
label1 = Label()
label1.config(text="Enter Image Folder Path")
label1.pack()
label1.place(x=160,y=40)
entry2 = Entry()
entry2.config(font='Calibri',width=50,borderwidth=5)
entry2.pack()
entry2.place(x=10,y=80)
label2 = Label()
label2.config(text="Enter Excel Path")
label2.pack()
label2.place(x=180,y=120)
entry3 = Entry()
entry3.config(font='Calibri',width=50,borderwidth=5)
entry3.pack()
entry3.place(x=10,y=220)
label3 = Label()
label3.config(text="Enter Source String Folder path")
label3.pack()
label3.place(x=150,y=260)
window.mainloop()
