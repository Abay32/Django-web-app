import os
import re
import sys
import time
import glob
import pandas as pd
import datetime as dt 
import pywintypes
import pythoncom

from datetime import datetime
from dateutil.relativedelta import relativedelta
from django.db import models
from django.contrib import messages

from win32com.client.gencache import EnsureDispatch

#selenium 
from subprocess import CREATE_NO_WINDOW
from selenium import webdriver
from selenium.webdriver import ActionChains
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver.support.select import Select
from selenium.webdriver.common.by import By 
from selenium.webdriver.support.wait import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException,\
                                       ElementNotInteractableException,\
                                       StaleElementReferenceException 
from pynput.keyboard import Key, Controller

# Create your models here.
class Event(models.Model):
    fradato =  models.DateTimeField()
    tildato = models.DateTimeField()
    forretning = models.CharField( max_length = 1000) 
    
class SalgstraineeEvent(models.Model):
    forretning = models.CharField( max_length = 1000)
    kontrollperiode_ukenummer = models.CharField( max_length= 600 )

class ProssesData(models.Model):
    listbox = models.CharField(max_length=1000)
    Velg_en_fil = models.CharField( max_length = 1000)
    popup_massage = models.CharField(default='',max_length= 200)

class Item(models.Model):
    name = models.CharField(max_length= 1000, default = '')
     
class SalgsTraineeProsessData(models.Model):
    velg_fil = models.CharField(max_length= 1000)
    velg_agentnummer = models.CharField(max_length= 1000)
    #velg_ansatt = models.CharField(max_length = 100, default = 0)

class DataProsesser:
    def __init__(self, form) -> None:  
        self.form_type = form

    def prepare_NextCom_ansattId_ukenr(self, filpath:str, fradato: str=''):
        
    

        if not fradato:
            file_navn = os.path.split(filpath)[1]
            agent_ = file_navn.split('_')  
            uke_nr = agent_[-1].split('.')[0].strip(' ')
            uke_yr_nr = uke_nr.split(' - ')
                    
        
        else:
            uke_yr_nr =  fradato.split(' - ')
        return uke_yr_nr[-1] + ' Uke ' + uke_yr_nr[0]
  
     
            
    def åpne_eksel_fil(self, filename:str):
       
        self.load_excel_file(filename)
        self.__showExcel__()

        #self.attachement_path = filename
            
    def create_mail(self, attachement_path):
        message = f"""<p style='color:black;font-size:15px;text-align:left;'>
        
        Hei, <br/><br/>

    Her legger du inn dine kommentarer til kontrollen, 
    og bekrefter at skjema for Salgstrainee er lagret i NextCom 
    på selgere som selger under Veiledning og Kontroll.
    </p>"""
        
        winobj = EnsureDispatch("Outlook.Application", pythoncom.CoInitialize())
        #outlook = winobj.GetNamespace('MAPI')

        mail = winobj.CreateItem(0)
        #if self.attachement_path:
        mail.Subject = os.path.split(attachement_path)[1]
        mail.To = 'franchisekvalitet@tryg.no'#self.values['-TIL_EPOST-']
        mail.Attachments.Add(attachement_path)
        mail.GetInspector 
        
        index = mail.HTMLBody.find('>', mail.HTMLBody.find('<body')) 
        mail.HTMLBody = mail.HTMLBody[:index + 1] + message + mail.HTMLBody[index + 1:] 
         
        
        mail.Display()
        #mail.Send()

    def __getprocessedData__(self) -> tuple:#if self.event == '-Agent_nr-':
        #if self.click_count >= 1:             
        main_dataframe = self.read_excel_csv()        
        df_filtered = self.__rearrangeData__(main_dataframe)

        if not df_filtered.empty:
            u_agent_list = self.__getUniqueAgentNavnNr__(df_filtered)      
        else:
            u_agent_list = []      
        return u_agent_list, df_filtered
            
    def __getUniqueAgentNavnNr__(self, df: pd.DataFrame) -> list:
        if self.form_type == '1.Linje Kontroll':
            Uniquedf = df[['Agent', 'Agent Nr']].drop_duplicates()
        else:
            Uniquedf = df[['Agent', 'Agent nr']].drop_duplicates()

        Uniquedf['Agent'] = Uniquedf['Agent'].str.title()
        Uniquedf.sort_values(by='Agent', ascending=True)
        
        if self.form_type == '1.Linje Kontroll':
            Uniquedf["Merged"] = Uniquedf['Agent Nr'].astype(str) +" - "+ Uniquedf["Agent"]
        else:
            Uniquedf["Merged"] = Uniquedf['Agent nr'].astype(str) +" - "+ Uniquedf["Agent"]

        uni_values = Uniquedf['Merged'].to_list()
        return uni_values
    #
    def __filterVedAgentnr__(self, df:pd.DataFrame, agentnr: str):
        if self.form_type == '1.Linje Kontroll':
            df_filtered = df[df['Agent Nr'] == agentnr]
        else:
            df_filtered = df[df['Agent nr'] == agentnr]

        if df_filtered.empty:
            print('There is no data in here')

        return df_filtered
    
    def __rearrangeData__(self,  df: pd.DataFrame) :
        # df = self.dataframe
        #print(df["Forretning"].to_list())
       # print(df)
        try:
            if 'Total' in df.iloc[:, 1].to_list(): #"Forretning"
                ur_row = df[df["Forretning"]=='Total'].index.tolist()[0]
                df = df.iloc[:ur_row-1]
            else:
                df = df
        except ValueError:
            df = df

        if self.form_type == '1.Linje Kontroll':
            try:
                df['Agent Nr'] = df['Agent Nr'].astype(str).str.split('.').str[0]
                df['Avtale Nr'] = df['Avtale Nr'].astype(str).str.split('.').str[0]

                df.rename(columns = {'P/B':'Typekunde (P/NL)'}, inplace = True)   
                df_filtered = df[(df['Salgskat.'] == 'N') | (df['Salgskat.'] == 'M')]    
            except KeyError:
                df_filtered = pd.DataFrame([])
                print('Fant ikke data for valgt periode.')       
        
        else:
            try:
                df['Agent nr'] = df['Agent nr'].astype(str).str.split('.').str[0]
                df_filtered = df
            except KeyError:
                df_filtered = pd.DataFrame([])
                print('Fant ikke data for valgt periode.')  
        
        if df_filtered.empty:
            print('Fant ikke data for valgt periode')
        return df_filtered    
    
    # get the best five agreements sold  by a seler 
    def __getTop5avtalenr__(self, df: pd.DataFrame) -> pd.DataFrame:

        df_grouped = df.groupby(['Agent', 'Agent Nr', 
                                 'Typekunde (P/NL)', 
                                 'Avtale Nr', 
                                 'Modul', 
                                 'Salgskat.'
                                 ])['Antall'].sum().reset_index()
        
        df_sorted = df_grouped.sort_values(by=['Typekunde (P/NL)', 
                                               'Modul', 
                                               'Salgskat.', 
                                               'Antall'
                                               ], 
                                                ascending=[True,
                                                           True, 
                                                           False, 
                                                           False], 
                                                kind='quicksort', 
                                                na_position = 'first')
        if df_sorted.shape[0] < 5:
            best_5 = df_sorted.iloc[0:df_sorted.shape[0], :]
        
        else:
            best_5 = df_sorted.iloc[0:5, :]
    
        return best_5
    
    def __getAgentnummer__(self, agent_nrs:list):

        
        return [agent_nr.split(' - ')[0].strip() for agent_nr in agent_nrs]
    
    def __getAgentnavn__(self, agent_navn:str):    
        return agent_navn[0].split(' - ')[-1].strip()  

    # Forms for kontrollpunkter and kontrollsalgstrainee
    def get_kontorol_form(self, agentnummer:list, df: pd.DataFrame):  
        agent_nrs = self.__getAgentnummer__(agentnummer)  
         
        dfs = []  
        if self.form_type == '1.Linje Kontroll':     
            for agen_nr in agent_nrs:
                
                df_filtered = self.__filterVedAgentnr__(df, agen_nr)
                df_best = self.__getTop5avtalenr__(df_filtered)         
                
                self.forretning = df.loc[1, 'Forretning']
                df_best['Forretning'] = self.forretning
                #print(df_best)                
                df_best_filtered = df_best[['Agent', 'Forretning', 'Typekunde (P/NL)', 'Avtale Nr']]
                dfs.append(df_best_filtered)
            
            
        else: # self.values['-Form_Type-'] == 'Oppfølging Salgstrainee':

            df.rename(columns={"Kunde": "Kundenavn"}, inplace=True)             
            df['Forretning'] = open('static\\forretning.txt.txt', 'r', encoding='utf-8').read() #self.values['-forretning-']             
                
            df['Agent nr'] = df['Agent nr'].astype(str).str.split('.').str[0]
            print(df.head())
            for agent_nr in agent_nrs:
                df_filtered = df[df['Agent nr'] == agent_nr]
                df_best = df_filtered[['Agent', 'Forretning', 'Kundenavn', 'Avtale Nr']]
                df_unique = df_best.drop_duplicates(subset=['Avtale Nr'], keep='first')
                #print('Unique data is :',df_best)
                dfs.append(df_unique)

        try:
            df_final = pd.concat([data for data in dfs],  axis=0)
            
            self.headers = df_final.columns.to_numpy() #.tolist()
            self.data_array = df_final.values 
        except ValueError:
            print('Ikke gyldig agentnummer.')
    
    def få_forretning(self, filepath:str):
        df = pd.read_excel(filepath, sheet_name='Salgskontroll')
        df.drop_duplicates(subset=['Forretning'], inplace=True)
        #print('Get forretning data _', df.head())
        forretning = str(df.loc[0, "Forretning"]).strip()
        return forretning
    
    def __savefilepaths__(self, agent_navn:str):
        file_path = os.path.join(os.path.expanduser("~"), "Downloads")
        
        fullpath = os.path.join(file_path, self.form_type)
        current_date = dt.datetime.now()
        if self.form_type == 'Oppfølging Salgstrainee':            
            #
            
            week_nr = self.få_uke_nummer()
            #print(week_nr)
            agentnavn = self.__getAgentnavn__(agent_navn)
            filename = f'{agentnavn}_salgstrainee_uke_{week_nr}.xlsx'            
        else:    
            #start_dato = self.values["-fradato-"]
            #til_dato = self.values["-tildato-"]

            #if start_dato and til_dato and self.er_digit_i_string(start_dato):
            #    fra_til_dato = '-'.join([start_dato, til_dato])
            #else:
            fra_til_dato = self.få_uke_nummer()
            #print('Fra-Til dato er er er er ererrrrrrrrreasdfsdsfasglkjrlkjgldf', fra_til_dato)
            filename = f'{self.forretning}_1.Linjekontroll_{fra_til_dato}.xlsx'

        self.attachement_path = os.path.join(fullpath, filename)
        self.workbook.SaveAs(self.attachement_path)


        #if self.values['-Form_Type-'] == '1.Linje Kontroll':     
        #    self.workbook.SaveAs(os.path.join(fullpath, '\Modefied_Kontrollskjema1_linjekontroll.xlsx')
    
    def __getFilePaths__(self):
        file_path = os.path.join(os.path.expanduser("~"), "Downloads")
        full_path = os.path.join(file_path, self.form_type)

        paths = glob.iglob(os.path.join(full_path, '*.xlsx'))
        return paths
    
    def __filePaths__(self):
        file_path = os.path.join(os.path.expanduser("~"), "Downloads")
        full_path = os.path.join(file_path, self.form_type)
        #print('the path where the file is :', full_path)
        if not os.path.exists(full_path):
            os.makedirs(full_path)

        if self.form_type == '1.Linje Kontroll':
            filename = '1linjekontroll.xlsx'
        else:
            filename = 'OppfølgingSalgstrainee_2021.xlsx'
        
        if  os.path.join(full_path, filename) not in glob.iglob(os.path.join(full_path, '*.xlsx')):
            print('What happend', os.path.join(full_path, filename), glob.iglob(os.path.join(full_path, '*.xlsx'))) # list(glob.iglob(full_path)))
            #if self.values['-Form_Type-'] == '1.Linje Kontroll':
            print(f'Skjemaet finnes ikke. Vennligst lagre skjemaet i {full_path} som "{filename}"')
            #else:
                #popup(f'Skjemaet finnes ikke. Vennligst lagre skjemaet i {full_path} som "Kontrollskjema_1_linjekontroll" ')
        else:   
            full_path = os.path.join(full_path, filename)
            #print('full path', full_path)  
        
        return full_path

    def resource_path(self, relative_path:str) -> str:
        try: 
            base_path = sys._MEIPASS
        except Exception:
            base_path = os.path.abspath(".")
        
        return os.path.join(base_path, relative_path)
    
    def load_excel_file(self, path):
        self.excel = EnsureDispatch('Excel.Application', pythoncom.CoInitialize())            
        self.excel.DisplayAlerts = False
        print('Yes we are her')
        self.workbook = self.excel.Workbooks.Open(path) 

    def er_digit_i_string(self, input_string:str):
        return bool(re.search(r'\d', input_string))
    
    # convert dataframe to excel
    def fyllutskjemaet(self, agent_navn: str):       
        
        full_path = self.__filePaths__()
        #try:
        # load_workbook(full_path)
        self.load_excel_file(full_path)

        if self.form_type == '1.Linje Kontroll':
            self.worksheet = self.workbook.Worksheets('Liste')
            startRow = 5 
            print('Yes we are her')
    
        elif self.form_type == 'Oppfølging Salgstrainee':
            self.worksheet = self.workbook.Worksheets('Salgskontroll')                
            startRow = 2 
        else:
            startRow = 0

        # get the data
        self.data = self.data_array.tolist()

        self.__fyllut__(startRow)
        
        columns = self.worksheet.Columns("A:C")
        columns.AutoFit()

        self.__savefilepaths__(agent_navn)              
        self.__showExcel__()
        #except AttributeError:
        #    print('Kunne ikke fylle ut skjemaet.')        
                #workbook.Close()

        #except pywintypes.com_error:           #

        #    print("Obs! Obs! Du har en fil åpen. Ved å lage nytt skjema vil det eksisterende slettes.")
            #self.workbook.Close()
            #self.excel.Quit()
    
    def __showExcel__(self):
        self.workbook.Visible = True
        self.excel.Visible = True
               
    # fill out the excel forms 
    def __fyllut__(self, startRow: int):
               
        for row in range(len(self.data)):
            row_ind = startRow + row#data.index(row)                
            row_data = self.data[row]
            #print('row data', row_data)    
            for col_ind, cell_data in enumerate(row_data):                 
                col_letter = col_ind + 1 # get_column_letter(col_ind + 1)                
                self.worksheet.Cells(row_ind, col_letter).Value = self.data[row][col_ind]

    # Read .csv, or .xlsx files using pandas   
    def read_excel_csv(self) -> pd.DataFrame:
             
        file_path = os.path.join(self.get_download_path(), 'data.xlsx') #r'Y:\MyPersonalData\Downloads\data.xlsx' # self.values["-FILE_PATH-"]
        if not os.path.exists(file_path):
            print('Filen finnes ikke i mappen.')
        if file_path[-4:] == 'xlsx':
            self.df = pd.read_excel(file_path)

        elif file_path[-3:] == 'csv':
            self.df = pd.read_csv(file_path)            
                
        self.df.dropna(inplace=True)

        return self.df
    
    # Returns the default downloads path for windows
    def get_download_path(self):
        """"""
        if os.name == 'nt':
            import winreg
            sub_key = r'SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders'
            downloads_guid = '{374DE290-123F-4565-9164-39C4925E467B}'
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, sub_key) as key:
                location = winreg.QueryValueEx(key, downloads_guid)[0]
            return location
        else:
            return os.path.join(os.path.expanduser('~'), 'downloads')

    # remove the file
    def remove_file(self):
        #print('remove an old file')
        file_path = os.path.join(self.get_download_path(), 'data.xlsx') #r"Y:\\MyPersonalData\Downloads\data.xlsx"
        print(file_path)
        if os.path.exists(file_path):
            try:
                os.remove(file_path)   
            except OSError as e:
                print(f'Error removing {file_path}: {e}')
        else:
            print(f'{file_path} ikke tligjengelig')

    # validate the inputs
    def validate_Sjema_type(self, form:str) -> list:

        self.isvalid = True
        self.invalidValues = []

        if len(form) == 0:
            self.invalidValues.append('Skjema Type')
            self.isvalid = False
        
        self.result = [self.isvalid, self.invalidValues]
        return self.result

    # Generate errors 
    def generate_error(self) -> str:

        self.error_message = ''

        for item in self.result[1]:
            self.error_message += '\nInvalid: ' + item

        return self.error_message

    def er_gammel_dato_data_inkludert(self, fradato: str,   skjematype:str) ->str:
        df = self.read_excel_csv()         
        df['Salgsdato'] = pd.to_datetime(df['Salgsdato'])#.astype("datetime64[ns]")
      
        if fradato:
            today = self.__getdatoeneFra_Uke_fjerdedelnr__(fradato,  skjematype)[0]
            
            today = dt.datetime.strptime(today, '%d/%m/%Y')
            print('the date is', today)
        else:
            
            today_df = df.sort_values(by='Salgsdato', ascending=False).reset_index(drop=True)        
            df_sor=today_df.reset_index(drop=True)
            df_cl = df_sor.dropna(subset='Salgsdato')
            
            format_string = "%Y-%m-%d %H:%M:%S"
            today =  str(df_cl.loc[0, 'Salgsdato']) 
            today = datetime.strptime(today, format_string)
            
        
        to_m_siden = today - relativedelta(months=2)
        
        #print('The date is', to_m_siden)
        data_outof_date = df[df['Salgsdato'] < to_m_siden]
       
        if data_outof_date.empty:
            return 'No'
        else:
            return 'Yes'
    
    def få_uke_nummer(self):
        dataframe = self.read_excel_csv()       
        dataframe['Salgsdato'] = pd.to_datetime(dataframe['Salgsdato'], dayfirst = True)#.astype('datetime64[ns]')
        dataframe['ddmmyyyy'] = dataframe['Salgsdato'].dt.to_period('Y')
        if self.form_type == 'Oppfølging Salgstrainee':
            dataframe['week'] = dataframe['Salgsdato'].dt.isocalendar().week  
            dataframe['year'] = dataframe['Salgsdato'].dt.isocalendar().year 
            #print('The week of the range of dates er:', dataframe['week'])
            return ' - '.join([str(dataframe['week'].to_list()[0]), str(dataframe['year'].to_list()[0])])
        else:
            start_dato = dataframe['Salgsdato'].min()
             
            til_dato = dataframe['Salgsdato'].max()
            
            return '-'.join([str(start_dato.strftime('%d-%m-%Y')), str(til_dato.strftime('%d-%m-%Y'))])
        
    def __datovalidasjon__(self, fradato: str, tildato: str):
        #if '-' not in week_nr: 
        #    popup('Feil dato-format')
        
        datolist = [fradato, tildato]
       
        periode = [re.sub(r'\W','', dato.strip()) for dato in  datolist]
         
        
        if len(periode) != 2:
            print('Feil i kontrollperiode. Vennligst sjekk riktig format: ddmmåå-ddmmåå')
        
        dateperiode = [dt.datetime.strptime(dato, '%d%m%y') if len(dato) == 6
                        else dt.datetime.strptime(dato, '%d%m%Y') for dato in periode]
        
        if dateperiode[0] > dateperiode[-1]:
            print('Til-dato må være senere enn Fra-dato. Seneste Til-dato er dagens dato')        

        dato_list = [dato.strftime('%d/%m/%Y') for dato in dateperiode]    
        return dato_list  
    
    def week_year_list(self):
        curr_date = dt.datetime.now() 
        curr_year = curr_date.strftime("%Y")
        curr_week = curr_date.strftime("%W")
        pre_year = int(curr_year)-1

        curr_week_year = [' - '.join([str(week), str(curr_year)]) for week in range(int(curr_week),0, -1)]
        pre_week_year = [' - '.join([str(week), str(pre_year)]) for week in range(52,int(curr_week), -1)]

        whole_ = curr_week_year + pre_week_year

        return whole_
    
    def __getdatoeneFra_Uke_fjerdedelnr__(self, week_nr: str, tildato:str='') -> list:
        #curr_date = dt.datetime.now()
        #curr_week = curr_date.strftime('%W')
        #year = curr_date.strftime("%Y")          

        #if int(curr_week) < int(week_nr):
        #    year = int(year) - 1        
        print('The form is ', self.form_type)
        if self.form_type == 'Oppfølging Salgstrainee':
            
            week_year = week_nr.split(' - ')
            week_nr = week_year[0]
            year = week_year[-1]

            first_day = dt.datetime.strptime(f'{year}-W{week_nr}-1', '%Y-W%W-%w').date()
            # Calculate the dates for the entire week by adding the corresponding number of days
            dates = [(first_day + dt.timedelta(days=i)).strftime("%d/%m/%Y") for i in range(7)]
        else:
            #tildato = self.values['-tildato-']
            dates = self.__datovalidasjon__(week_nr, tildato) 

        return dates

# Backend algorithimer og prosesser 
class HenteDatafraPoweBI:

    def __init__(self) -> None:         
        self.window_handle = None
        

    def resource_path(self, relative_path:str) -> str:
        try: 
            base_path = sys._MEIPASS
        except Exception:
            base_path = os.path.abspath(".")
        
        return os.path.join(base_path, relative_path)
        
    def switch_browser_tab(self, tabnr):
        self.window_handle = self.browser.window_handles[tabnr]
        self.browser.switch_to.window(self.window_handle)

    def waitforVisible(self, by, string: str, time_out: float=5):
        self.headervisible = EC.visibility_of_all_elements_located((by, string))
        #headervisible = EC.element_to_be_clickable((by, string))
        wait = WebDriverWait(self.browser, timeout=time_out).until(self.headervisible)

        return wait

    def waitfor_clickable(self, by, string: str, time_out: float=10):
        self.headervisible = EC.element_to_be_clickable((by, string))
        clickable = WebDriverWait(self.browser, timeout=time_out).until(self.headervisible)

        return clickable

    def edge_options(self):
        self.edgeOption = webdriver.EdgeOptions()
        self.edgeOption.use_chromium = True # type: ignore
        self.edgeOption.add_argument("--remote-debugging-port=5555")
        self.edgeOption.add_experimental_option('excludeSwitches', ['enable-logging'])
        
        return self.edgeOption

    def launchPoweBI(self, url) -> object:
        # self.edge_options = self.edge_options()
        self.service= EdgeService()
        self.service.creation_flags = CREATE_NO_WINDOW#0x08000000

        self.browser = webdriver.Edge(service=self.service, options=self.edge_options())
        self.browser.get(url)   

        return self.browser 
    
    def __hoverelement__(self, hoverxpath:str, klik_xpaths: str):        
        hover_elem = self.waitfor_clickable(By.XPATH, hoverxpath) #self.browser.find_element(By.XPATH, hoverxpath)#self.xp.__hoverelem__
        action = ActionChains(self.browser)
        action.move_to_element(hover_elem).perform()

        dotsbutton_elem = self.waitfor_clickable(By.XPATH, klik_xpaths) # self.xp.__disappearing_elem__
        dotsbutton_elem.click()

    def refresh_powerBI(self):
        reset = self.waitfor_clickable(By.XPATH, '//*[@class = "app-bar-right"]/button[1]/mat-icon', 2)
        reset.click()

        pop_reset = self.waitfor_clickable(By.XPATH, '//*[@class = "pbi-dialog-footer-actions templateActions ng-star-inserted"]/button[1]', 2)
        pop_reset.click()

    def __setteInnedato__(self,  dato: list, fradato_xpath: str, tildato_xpath: str):
        
        #print('Dates er her', dato)
        pbi_tab = self.browser.window_handles[0]
        self.browser.switch_to.window(pbi_tab)
        
        """if kjematype == '1.Linje Kontroll':
            clear_button_nr = (1, 2, 4, 5, 6, 7, 8, 9, 10, 3)
        else:
            clear_button_nr = (1, 2, 3,5,6)

        #clear_button = ('(//*[@class = "slicer-header-title"])[3]/span','(//*[@class = "slicer-header-title"])[5]/span', '(//*[@class = "slicer-header-title"])[6]/span', '(//*[@class = "slicer-header-title"])[1]/span', '(//*[@class = "slicer-header-title"])[2]/span')
        for i in clear_button_nr:            
            #clear_button_path = '(//*[@class = "slicer-header-title"])[5]/span'
            #hover_elem_path = '(//*[@class = "slicer-header-title"])[5]'
            #else:
            clear_button_path = f'(//*[@class = "slicer-header-title"])[{i}]/span'
            hover_elem_path = f'(//*[@class = "slicer-header-title"])[{i}]'
            self.__hoverelement__(hover_elem_path, clear_button_path)"""
        

        try:
            self.refresh_powerBI()

        except TimeoutException:
            pass

        
        time.sleep(2)             
        fra_input = self.waitfor_clickable(By.XPATH, fradato_xpath, 20) #self.browser.find_element(By.XPATH, fradato_xpath)#.clear() #self.xp.__frasalgdato__
        fra_input.clear()
        time.sleep(1)
        fra_input.send_keys(dato[0])
        
        til_input = self.waitfor_clickable(By.XPATH, tildato_xpath, 20) #self.xp.__tildato__
        til_input.clear()
       
        til_input.send_keys(dato[-1]) 
        
        #check_date = self.browser.find_element(By.XPATH, fradato_xpath)
        #print('The dates er different',check_date.get_attribute('aria-label'))
    
    
    # ----------------How to Find Xpath of an Element that--------------------------------------
    # --------------------disappears once cursor is moved away from it-------------------------------
    # Right-click on the page and select "Inspect" or press the F12 key to open the developer tools.
    # Click on the "Console" tab.
    # Type the following command and press Enter: debugger;
    # Move your cursor over the element to trigger it.
    # The JavaScript code will pause at the debugger; 
    #           command. You can now inspect the element and 
    #           determine its XPath as described above.
    # Once you have finished inspecting the element, 
    #                      click the "Resume script execution" button (or press F8) 
    #                               to continue running the JavaScript code


    def __export_Data__(self, xpaths: tuple[str, str, str, str]):
        # tuple(hoverelem, disappearing_elemn, exportdata1, exportdata2)
        
        try:
            hover_elem = self.browser.find_element(By.XPATH, xpaths[0])#self.xp.__hoverelem__
            action = ActionChains(self.browser)
            action.move_to_element(hover_elem).perform()
        
            dotsbutton_elem = self.waitfor_clickable(By.XPATH, xpaths[1]) # self.xp.__disappearing_elem__
            dotsbutton_elem.click()
            
            export_data = self.waitfor_clickable(By.XPATH, xpaths[2]) #self.xp.__exportdata1__
            export_data.click()
            
            save_data = self.waitfor_clickable(By.XPATH, xpaths[3]) # self.xp.__exportdata2__
            save_data.click()
        except TimeoutException:
            print("Tidsavbrudd: Det tok for lang tid å laste data, vennligst prøv igjen!"
                  #font = ("Helvetica", 12),
                  #title= 'Tidsavbrudd',
                  #icon=self.resource_path('images\\FPiF.ico'),
                  #button_color='Red2'
                  )
    
    def search_selskap(self, forretning: str):        
        condition = True
        self.week_count = 0 
        self.selskap_finnes = True

        while condition:   
            self.week_count += 1               
            row_elements = self.waitforVisible(By.XPATH, '//*[@class="row"]', 2)             

            for row_element in row_elements:  
                 
                if forretning == row_element.text:
                    time.sleep(1)

                    row_element.click() 
                    condition = False 
                    return
                     
                if self.week_count > 12:
                    self.selskap_finnes = False 
                    print(f'Valgt selskap: {forretning} finnes ikke i Power BI'
                          #title='Velg selskap',
                          #icon= self.resource_path('images\\FPiF.ico'),
                          #font=('Helveica', 12),
                          #button_color='Red2'
                          )
                    condition = False
                    return  
            if row_elements[-1].text  <= forretning:
                self.browser.execute_script(
                    "arguments[0].scrollIntoView({behavior: 'instant', block: 'start', inline: 'start'});",
                    row_elements[-1]
                )
            else: 
                self.browser.execute_script(
                    "arguments[0].scrollIntoView({behavior: 'instant', block: 'end', inline: 'start'});",
                    row_elements[0]
                )
        
    def valg_Forretning(self, kjematype: str, forretning: str, xpath: str):
        try:
            #if kjematype == '1.Linje Kontroll':
            #    clear_path = '(//*[@class = "slicer-header-clear enable-hover"])[3]'
            #    self.__hoverelement__(xpath, clear_path)
            
            #input('press enter to --')
            
            #if forretning and self.selskap_finnes: 
            forre_elem = self.waitfor_clickable(By.XPATH, xpath)
            forre_elem.click()  
            #print('I dont kow what happened here')  

            self.search_selskap(forretning)           

            if kjematype == '1.Linje Kontroll':
                forre_elem.click()    
                

        except TimeoutException:

            print('Tidsavbrudd: Det tok for lang tid å laste data, vennligst prøv igjen!' 
                  #font = ("Helvetica", 12),
                  #title ='Tidsavbrudd',
                  #icon =self.resource_path('images\\FPiF.ico'),
                  #button_color='Red2'
                  )

class LasteOpptilNextCom:

    def __init__(self, browser, xpath) -> None:
        self.xp = xpath
        self.window_handle = None
        self.browser = browser
    
    def resource_path(self, relative_path:str) -> str:
        try: 
            base_path = sys._MEIPASS
        except Exception:
            base_path = os.path.abspath(".")
        
        return os.path.join(base_path, relative_path)
    
    def waitfor_clickable(self, by, string: str, waitingtime: float=10):
        self.headervisible = EC.element_to_be_clickable((by, string))
        clickable = WebDriverWait(self.browser, timeout=waitingtime).until(self.headervisible)

        return clickable
    
    def waitforVisible(self, by, string: str, waitingtime: float=10):
        self.headervisible = EC.visibility_of_element_located((by, string))
        #headervisible = EC.element_to_be_clickable((by, string))
        visible = WebDriverWait(self.browser, timeout=waitingtime).until(self.headervisible)
        return visible
    
    def launchNextCom(self):
        #browser.implicitly_wait(30)
        self.browser.execute_script("window.open('https://tryg.nextcom.no/v1#!','nextcom');")
        self.browser.switch_to.window('nextcom') 
        #input("Log into Kundenøkkelen and press Enter here")
    
    def klikk_på_ENTERPRISE(self, request: object):
        try:
            ENTER = self.waitfor_clickable(By.XPATH, self.xp.__enterprise__)
            #self.browser.find_element(By.XPATH, '//*[@id="divMenu"]/div[2]/ul/li[4]/div/div/span/span')
            ENTER.click()
        except TimeoutException:
            messages.info(request, 'Tidsavbrudd: Det tok for lang tid å laste data, vennligst prøv igjen!')
    
    def klikk_personal(self, request:object):
        try:
            personal = self.waitfor_clickable(By.XPATH, self.xp.__personal__)
            #self.browser.find_element(By.XPATH, '//*[@id="divMenu"]/div[2]/ul/li[4]/ul/li[2]')
            personal.click() 

        except ElementNotInteractableException:
            self.klikk_på_ENTERPRISE(request)
            personal = self.waitfor_clickable(By.XPATH, self.xp.__personal__)
            personal.click()

    def klikk_organisasjon(self, request:object):
        orga = self.browser.find_element(By.XPATH, self.xp.__organization__)        
        if not orga.text:# != 'Organisasjon':
            orga.click()
        #except: #ElementNotInteractableException:
        else:
            self.klikk_på_ENTERPRISE(request)
            orga = self.waitfor_clickable(By.XPATH, self.xp.__organization__)
            orga.click()
        #print('organisation', orga.text)

    # It uses to open Franchise kontor 
    def klikk_Franchise_kontor(self, franchisekontornavn:str, request: object):
        elements = self.browser.find_elements(By.XPATH, '(//*[@id="157"])/ul/li')# '(//*[@class="jstree-children"])[1]/li/a')# '/html/body/table/tbody/tr[2]/td/ul/li[10]/ul/li')
        # (//*[@id="157"])/ul/li
        num_kontor = len(elements)
        #print('Nummer av kotor er:', num_kontor)

        if num_kontor == 0:            
            self.klikk_på_Tilbake(self.xp.__organstilbake__)
            time.sleep(1.25)
            elements = self.browser.find_elements(By.XPATH, '(//*[@id="157"])/ul/li')#'(//*[@class="jstree-children"])[1]/li/a')# '/html/body/table/tbody/tr[2]/td/ul/li[10]/ul/li')
            num_kontor = len(elements)
        print('num_kontor er', num_kontor)

        #iter = 0 # Litt dårlig men vi må      
        for iter in range(num_kontor):
            konto = self.waitfor_clickable(By.XPATH, f'(//*[@id="157"])/ul/li[{iter+1}]/a') 
                                           #f'(//*[@class="jstree-children"])[1]/li[{iter+1}]/a')
            print('Konto navn:', konto.text.upper(), franchisekontornavn)
            if konto.text.upper()  == franchisekontornavn:
                actionchain = ActionChains(self.browser)
                actionchain.double_click(konto).perform()
                break
        else:            
            messages.info(request, f"Valgt selskap: {franchisekontornavn} finnes ikke i NextCom!")            
    # It collects active  name and NextCom ID nummber of employee of 
    # a Franchise organization 
    def få_ansatte_list(self) -> list[str]:
        elements = self.browser.find_elements(By.XPATH, '//*[@id = "tdTree"]/ul/li')
        length = len(elements)       
        
        ansatt_navn, ansatt_id = [], []
        for iter in range(length):
            maper = self.waitforVisible(By.XPATH, f'//*[@id = "tdTree"]/ul/li[{iter+1}]/a', 0.5)
            if ('Tidligere ansatte' in maper.text) or ('Styret' in maper.text):
                continue

            __ansatxpath__ = f'(//*[@id = "tdTree"])/ul/li[{iter+1}]/ul/li'
            for iter2 in range(len(self.browser.find_elements(By.XPATH, __ansatxpath__))):
                __ansatexpath__ = f'(//*[@id = "tdTree"])/ul/li[{iter+1}]/ul/li[{iter2}+1]'
                ansatnavn = self.waitfor_clickable(By.XPATH, __ansatexpath__, 1)
                navn = ansatnavn.text.strip()

                if navn == 'Legg til ansatt':
                    continue
                _id = ansatnavn.get_attribute('id').split('_')[-1].strip()
                ansatt_id.append(_id)#+' - '+navn
                #TODO: 
                navn_list = [rennavn for rennavn in navn.split(' ') if '...' not in rennavn]
                if navn_list[-1] == navn_list[-2]:
                    navn_list.pop(-1)
                navn = navn_list[-1] + ' ' + ' '.join(navn_list[:-1])

                 

                ansatt_navn.append(navn.strip())        
        ansatt_list = self.get_sorted_ansat_list(ansatt_id, ansatt_navn)

        return ansatt_list 

    def get_sorted_ansat_list(self,ansatid: list, ansatnavn:list) -> list:

        data = {'AnsattId':ansatid, 'Ansatnavn':ansatnavn}        
        ansat_df = pd.DataFrame(data)
        sorted_df = ansat_df.sort_values(by='Ansatnavn', ascending=True)        
        sorted_df['merged'] = sorted_df.AnsattId.astype(str) + ' - ' + sorted_df.Ansatnavn
        
        return list(sorted_df['merged'])
    
    #Used to swich fram from default frame to Main frame
    def __switchToiframeMain__(self):
        iframe = self.browser.find_element(By.XPATH, self.xp.__iframeMain__)
        self.browser.switch_to.frame(iframe)
    

    # Usef to switch active frame from main to Employee Menu\
    def __switchToiframeEmployeeMenu__(self): 
        iframe2 = self.browser.find_element(By.XPATH, '//*[@id="EmployeeMenu"]')
        self.browser.switch_to.frame(iframe2)
    
    #Used to switch frame from main to Organisasjon menu
    def __switchToiframeOrganisasjonMenu__(self): 
        iframe2 = self.browser.find_element(By.XPATH, '//*[@id="OrganisationMenu"]')
        self.browser.switch_to.frame(iframe2)
        
    # Used to select the employe from Nextcom list
    def valg_ansatte_(self, emp_navn: str):     

        #employId = employId.split(' - ')[0].strip()    
        
        ansattID = f'//a[@role= "treeitem" and contains(text(), "{emp_navn}")]'
        print('Employee Id is', ansattID)
        anssate = self.waitfor_clickable(By.XPATH, ansattID, 2)
        anssate.click()
    
    #It opens the Administrator page 
    def klikk_på_administrator(self):
        adminis = self.waitfor_clickable(By.XPATH, '//*[@id="CatID_201_anchor"]')
        adminis.click()

    # It opens the salgstrainee page 
    def klikk_på_salgstrainee(self, request: object):
        try:
            trainee = self.waitfor_clickable(By.XPATH, '//*[@id="10009"]')
            trainee.click()
        except TimeoutException:
            messages.info(request, 'Tidsavbrudd: Det tok for lang tid å laste.')
        self.browser.switch_to.default_content()

    # It pushes the web to the previous page
    def klikk_på_Tilbake(self, xpath:str): 
        try:                                          
            tilbake = self.waitfor_clickable(By.XPATH, xpath, 1)            
            tilbake.click()
        except TimeoutException:
            pass
            
    # It ceates a salgstrainee-plan 
    def __Set_antallUker__(self, antalluker: str, dato: str):     
        #time.sleep(2)   
        antall = self.waitforVisible(By.XPATH, '//*[@id="inpWeeks"]')
        
        antall.clear()
        antall.send_keys(int(antalluker))

        dato_ = self.waitforVisible(By.XPATH, '//*[@id="inpActivatedDate"]')
        dato_.clear()
        dato_.send_keys(dato)
        self.waitfor_clickable(By.XPATH, '//*[@id="frmStart"]/div[3]/div[2]/button').click()
    
    

    # It searches the right week nummber for uploading a file
    def search_ukene(self, ukevale: str):          
         
        xpath_lastOpp = self.xp.__lasteOpp1__+'tr' 
        self.waitforVisible(By.XPATH, xpath_lastOpp, 2)
        file_input = self.browser.find_elements(By.XPATH, xpath_lastOpp) 
        
        for row in range(len(file_input)):
            if ukevale in file_input[row].text:

                #cheek if the week allready occupied 
                xpath_lastOpp = self.xp.__lasteOpp1__+f'tr[{row+1}]/td[5]'   
                file_input1 = self.waitforVisible(By.XPATH, xpath_lastOpp, 2)
                #print('Status', file_input1.text)

                if 'Ok' in file_input1.text:                
                    print(f'Filen er allerede lastet opp på uke {ukevale}.')    


                xpath_lastOpp = self.xp.__lasteOpp1__+f'tr[{row+1}]/td[3]'   
                choosfile = self.waitfor_clickable(By.XPATH, xpath_lastOpp, 1)
                 
                try:
                    choosfile.click()
                except:
                    choosfile.click()            
                break   

                             
        else:
            print(f'Uke {ukevale} er ikke en del av salgstrainee-planen i NextCom.')
            
    # upload excel arke             
    def laste_opp(self, ukevale: str, file_path: str, erførstegang: bool= True):
        if erførstegang:
            self.__switchToiframeMain__()
            
            iframe2 = self.browser.find_element(By.XPATH, '//*[@id="EmployeeMain"]')
            self.browser.switch_to.frame(iframe2)    
        
        self.search_ukene(ukevale)   
        file_dialog = self.browser.switch_to.active_element           
        file_dialog.send_keys(file_path) 
        #file_dialog.submit()   
        ##file_dialog.Close()
        ##self.browser.switch_to.alert().dismiss()
        
        
        time.sleep(2)
        keyboard = Controller() 
        #try:
        for _ in range(3):
            keyboard.press(Key.tab)
            keyboard.release(Key.tab)
         
        
        keyboard.press(Key.enter)
        keyboard.release(Key.enter)

        self.browser.switch_to.default_content()
        
class Xpath:
    __pbiurl__ = 'https://app.powerbi.com/groups/me/apps/64a8e909-1807-48e4-8846-ee51d02a4b52/reports/ff918756-e8c8-409d-8d9d-c120201f4d67/ReportSectionf61839418d0ea99b33d7'
    __pbiurl_linjekontroll__ = 'https://app.powerbi.com/groups/me/apps/6e5cc61e-d889-4734-a27e-13d68618fc66/reports/87f90cd6-aee4-4061-9609-40dcb4443b76/ReportSection0cbc75f4b1057c256d1d?ctid=0fadfa8b-6e6e-44b1-a381-6203bfe1a199&experience=power-bi'

    __oversiktsalg__ = '//*[@id="appNavPane"]/app-navigation-list/mat-list/mat-list-item[5]/span/app-navigation-list/mat-list/mat-list-item[6]/span/div/span'
    __frasalgdato__ = '//*[@class = "date-slicer-range"]/div[1]/div/input'              

    __tildato__ = '//*[@class = "date-slicer-range"]/div[2]/div/input'
    
    __salesnorway__ = '//*[@id="appNavPane"]/app-navigation-list/mat-list/mat-list-item[17]/span/div/span'
    __salesPIF__    = '//*[@id="appNavPane"]/app-navigation-list/mat-list/mat-list-item[17]/span/app-navigation-list/mat-list/mat-list-item[1]/span/div/span'

    __iframeMain__ = '//*[@id="iframeMain"]'                 
    __lasteOpp1__  = '//*[@class = "row"]/table/tbody/'

                    
    __forretning1__ ='(//*[@class = "slicer-dropdown-menu"])[3]/i' #'//*[@id="pvExplorationHost"]/div/div/exploration/div/explore-canvas/div/div[2]/div/div[2]/div[2]/visual-container-repeat/visual-container[6]/transform/div/div[2]/div/visual-modern/div/div/div[2]/div'
    __forretning1_linjeKontroll__   =  '(//*[@class="dropdown-chevron powervisuals-glyph chevron-down"])[3]' #'//*[@id="pvExplorationHost"]/div/div/exploration/div/explore-canvas/div/div[2]/div/div[2]/div[2]/visual-container-repeat/visual-container[5]/transform/div/div[2]/div/visual-modern/div/div/div[2]/div'
                                        
    
    __forretning2__ = '//*[@id="slicer-dropdown-popup-a-f15f-e160-a85f-f1494e2a1be6"]/div[1]/div/div[2]/div/div[1]/div/div'
    __hoverelem__ = '(//*[@class = "scrollable-cells-container "])'# '//*[@id="pvExplorationHost"]/div/div/exploration/div/explore-canvas/div/div[2]/div/div[2]/div[2]/visual-container-repeat/visual-container[10]/transform/div/div[2]/div/visual-modern/div/div/div[2]/div[1]/div[1]/div/div/div/div[11]'
    
    __hoverelem_linjeKontroll__ = '//*[@class="pivotTableCellWrap cell-interactive main-cell "][13]' #'//*[@id="pvExplorationHost"]/div/div/exploration/div/explore-canvas/div/div[2]/div/div[2]/div[2]/visual-container-repeat/visual-container[14]/transform/div/div[2]/div/visual-modern/div/div/div[2]/div[1]/div[1]/div/div/div/div[14]'
    
    __disappearing_elem__ =    '//*[@id="pvExplorationHost"]/div/div/exploration/div/explore-canvas/div/div[2]/div/div[2]/div[2]/visual-container-repeat/visual-container[10]/transform/div/visual-container-header/div/div/div/visual-container-options-menu/visual-header-item-container/div/button/i'
    __disappearing_elem_linjeKontroll__ = '//*[@id="pvExplorationHost"]/div/div/exploration/div/explore-canvas/div/div[2]/div/div[2]/div[2]/visual-container-repeat/visual-container[14]/transform/div/visual-container-header/div/div/div/visual-container-options-menu/visual-header-item-container/div/button/i'
    
    
    __exportdata1__ ='(//*[@class = "pbi-menu-item ng-star-inserted"])[2]'# '//*[@class = "cdk-overlay-connected-position-bounding-box"]/div/ng-component/pbi-menu/button[3]'                      
    __exportdata2__ = '//*[@class="mat-dialog-actions"]/button[1]'
                    

    export_paths = (__hoverelem__, __disappearing_elem__, __exportdata1__, __exportdata2__)
    export_paths_linjeKotroll = (__hoverelem_linjeKontroll__, __disappearing_elem_linjeKontroll__, __exportdata1__, __exportdata2__)

    __enterprise__ = '//*[@id="divMenu"]/div[2]/ul/li[4]/div/div/span/span'
    __personal__   = '//*[@id="divMenu"]/div[2]/ul/li[4]/ul/li[2]'
    __organization__ = '//*[@id="divMenu"]/div[2]/ul/li[4]/ul/li[1]'

    __persontilbake__ = '//*[@id="228"]/span'
                        
    __organstilbake__ = '//*[@id="128"]/span'

    # to do 
             
Forretning_liste = ['',
    'AGIOS AS', 
    'ATTRAKTIV FORSIKRING AS', 
    'BORG FORSIKRING AS', 
    'CARISMA AS', 
    'SØR FORSIKRING AS', 
    'CAVAL VEST AS BERGEN', 
    'CAVAL VEST AS ROGALAND', 
    'CAVAL ØST AS OSLO', 
    'DIN FORSIKRINGSPARTNER AS', 
    'DRAMMEN FORSIKRING', 
    'FINANS PARTNER AS', 
    'FINNMARK FORSIKRINGSSENTER', 
    'FORENEDE FORSIKRING AS', 
    'FORSIKRINGSHUSET VEST AS', 
    'FOSSMARK ASSURANSE AS', 
    'HAMAR FINANS OG FORSIKRING AS', 
    'HAUGALANDET FORSIKRING AS', 
    'JEFA AS', 
    'LYBERG & PARTNERE AS', 
    'MANO FORSIKRING AS', 
    'MIDT-NORGE FORSIKRING AS', 
    'MIDT-NORGE FORSIKRING NORD AS', 
    'MOEMENTUM FORSIKRING AS', 
    'MORENO AS', 
    'MT FINANS AS', 
    'MT FINANS AS LEVANGER', 
    'NAMDAL ASSURANSE AS', 
    'NB & PARTNERE AS', 
    'NB & PARTNERE AS LARVIK', 
    'NB & PARTNERE AS TELEMARK', 
    'NEDRE GLOMMEN ASSURANSE AS', 
    'NORDLAND FORSIKRING AS', 
    'NORDLAND FORSIKRING AS HADSEL', 
    'NORDVEST FORSIKRING AS', 
    'NORDVEST FORSIKRINGSPARTNERE AS', 
    'OTRA FORSIKRING AS', 
    'PRONANS FORSIKRING AS', 
    'ROMERIKE FORSIKRINGSSENTER AS', 
    'SOTRA FORSIKRING AS', 
    'SUNNHORDLAND FORSIKRING AS', 
    'TORJUSSEN & PARTNERE AS', 
    'TROMSØ FORSIKRINGSSENTER AS',  
    'TROMSØ FORSIKRINGSSENTER AS AVD', 
    'TØNSBERG OG BORRE ASSURANSE', 
    'TØNSBERG OG BORRE ASS. AS NORD', 
    'VEST ASSURANSE AS', 
    'VESTFOLD ASSURANSE AS', 
    'VESTFOLD FORSIKRING OG PENSJON', 
    'VIKEN FORSIKRING AS', 
    'VOSS FORSIKRING AS', 
    'ØST FORSIKRING AS'
]