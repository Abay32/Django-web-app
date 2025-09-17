import os
import time
import json
import ctypes
from django.shortcuts import render, redirect
from django.http import JsonResponse, HttpResponse
from .forms import EventForm,\
                   ProsessDataForm,\
                   OpprettEpostForm,\
                   S_UttrekkForm,\
                   SalgsTraineeProsessDataForm,\
                   LasteOppNextComForm,\
                   PopupForm, LasteOppForm

from .models import HenteDatafraPoweBI,\
     LasteOpptilNextCom, DataProsesser,\
         Xpath as xp
from django.shortcuts import render, redirect
from django.contrib import messages
from django import template


from selenium.common.exceptions import TimeoutException,\
                                       ElementNotInteractableException,\
                                       StaleElementReferenceException


# Create your views here.
# date_input_app/views.py

def home_view(request):         
    content = "This is the content fetched by the AJAX request."
    return render(request, 'home.html')

def uppdate_list(dp: object):    
    agentmr,_ = dp.__getprocessedData__()

    # print('I dont know what to do!', agentmr)

    return agentmr
powerBI = HenteDatafraPoweBI()
def start_edge(form:str):   

    os.system('taskkill /f /im msedge.exe')
    if form == '1.Linje Kontroll':
        browser = powerBI.launchPoweBI(xp.__pbiurl_linjekontroll__)  
    else:
        browser = powerBI.launchPoweBI(xp.__pbiurl__)  

    return powerBI, browser
 
#powerBI, _ = start_edge() 

# Førstelinje kontroll backend
def første_linje_kontroll(request):    
    dp = DataProsesser('1.Linje Kontroll')
        
    file_path = os.path.join(dp.get_download_path(), 'data.xlsx') #r"Y:\\MyPersonalData\Downloads\data.xlsx"
    dp.attachement_path = ''
     
   
    if request.method == 'POST':              
        if 'fradato' in ''.join(request.POST.dict().keys()):
            print('fradato er fant', request.POST.dict())   
            uttrekk_form = EventForm(request.POST) 
            if uttrekk_form.is_valid() :
                uttrekk_form.save()                

                print('form :', uttrekk_form.cleaned_data)
                fradato = uttrekk_form.cleaned_data['fradato'].strftime('%d-%m-%Y')
                tildato = uttrekk_form.cleaned_data['tildato'].strftime('%d-%m-%Y')
                forretnig = uttrekk_form.cleaned_data['forretning']         

                click_count = request.session.get('click_count', 0)  
                click_count += 1  
                request.session['click_count'] = click_count             
                 
                if click_count == 1:
                    os.system('taskkill /f /im msedge.exe')                     
                    browser = powerBI.launchPoweBI(xp.__pbiurl_linjekontroll__)   
                time.sleep(2)

                try:     
                    dates = dp.__getdatoeneFra_Uke_fjerdedelnr__(fradato, tildato)                  
                    try:
                        powerBI.__setteInnedato__(dates,  xp.__frasalgdato__,  xp.__tildato__)          
                    except:
                        powerBI.__setteInnedato__(dates,  xp.__frasalgdato__,  xp.__tildato__)   
                    powerBI.valg_Forretning('1.Linje Kontroll', forretnig,  xp.__forretning1_linjeKontroll__)                    
                    
                    # remove eksisterende fil og laste ned ny uttrekk
                    if powerBI.selskap_finnes:
                        dp.remove_file()
                        powerBI.__export_Data__(xp.export_paths_linjeKotroll)     

                # TODO: ElementClickInterceptedException      
                
                except ValueError:
                    pass                    
                    print('Timeout')
                except TimeoutException:
                    messages.info(request, 'Tidsavbrudd: Det tok for lang tid å laste.')        
              
            else:
                #messages.info(request, 'Edge skal slettes')
                messages.info(request, 'Feil ingangene. Prøve en gang til!')
                render(request, 'førstelinjekontroll.html')
            
            time.sleep(10)            
             
            if os.path.exists(file_path) and request.session['click_count'] >= 1:
                age_nr = uppdate_list(dp)     
            else:
                age_nr = []       
            data_form = ProsessDataForm(age_nr)
            #popupform = PopupForm()
            if dp.attachement_path:
                opprett_epost_form = OpprettEpostForm([dp.attachement_path])#
            else:
                opprett_epost_form = OpprettEpostForm( list(dp.__getFilePaths__()) )
            

        elif 'listbox' in ''.join(request.POST.dict()):
            if os.path.exists(file_path) and request.session['click_count']>=1:
                age_nr = uppdate_list(dp)     
            else:
                age_nr = []                 
            data_form = ProsessDataForm(age_nr, request.POST)
            
            if data_form.is_valid():
                data_form.save() 
                agent_nr = data_form.cleaned_data['listbox']
                
                _, df_filtered = dp.__getprocessedData__()   
                if agent_nr: 
                    dp.get_kontorol_form(agent_nr, df_filtered)  
                else:
                    messages.info(request, 'Venligst, velg agentnavn/nr')                
                dp.fyllutskjemaet('Kontrollskjema_1_linjekontroll.xlsx')      
                
            else:                 
                messages.info(request, 'Feil ingangene. Prøve engang til med riktig ingang')
                render(request, 'førstelinjekontroll.html')
                
            uttrekk_form = EventForm()    
            #popupform = PopupForm()
            if dp.attachement_path:
                opprett_epost_form = OpprettEpostForm([dp.attachement_path])#
            else:
                opprett_epost_form = OpprettEpostForm( list(dp.__getFilePaths__()) )

        elif 'Velg_en_fil' in ''.join( request.POST.dict() ):
            
            print('Vi er i opprettepost felte')
            if dp.attachement_path:
                opprett_epost_form = OpprettEpostForm([dp.attachement_path], request.POST)
            else:
                opprett_epost_form = OpprettEpostForm(list(dp.__getFilePaths__()),request.POST)

            

            if opprett_epost_form.is_valid():
                attachment_path = opprett_epost_form.cleaned_data['Velg_en_fil']
                if attachment_path and not request.POST.get("get_ansattnavn"):
                    dp.åpne_eksel_fil(attachment_path)



                #TODO: add a form here
                #popupform = PopupForm(request.POST)

                print('The form is:', request.POST.get("get_ansattnavn"))


                request.session['popup'] = attachment_path
                if request.POST.get("get_ansattnavn") : 
                    dp.create_mail(attachment_path)
                opprett_epost_form.save()
            else:
                messages.info(request, 'Feil info: prøve en gang til')
                render(request, 'førstelinjekontroll.html')
            
            if os.path.exists(file_path) and request.session['click_count'] >= 1:
                age_nr = uppdate_list(dp)     
            else:
                age_nr = []

            uttrekk_form = EventForm()            
            data_form = ProsessDataForm(age_nr)   
        #else:
        #    messages.info(request, 'Noen gikk galt. Være sikker at du velg obligatoriske feltene.')  

    else:
        request.session['click_count'] = 0
        request.session['popup'] = ''
        print('Not a chance')
        if os.path.exists(file_path) and request.session['click_count'] >= 1:
            age_nr = uppdate_list(dp)     
        else:
            age_nr = [] 

        uttrekk_form = EventForm()
        data_form = ProsessDataForm(age_nr)
        if dp.attachement_path:
            opprett_epost_form = OpprettEpostForm([dp.attachement_path])
        else: 
            opprett_epost_form = OpprettEpostForm( list( dp.__getFilePaths__() ) )
    click_count = request.session['click_count']
    #agentnr = request.session['agentnr'] = age_nr
    #popupform = PopupForm()
    #popup = request.session['popup']
    
    try:
        context = {'click_count': click_count,  
                    'uttrekk_form': uttrekk_form, 
                    'data_form': data_form, 
                    'opprett_epost_form': opprett_epost_form
                }  
    except: # UnboundLocalError:
        uttrekk_form = EventForm()
        data_form = ProsessDataForm( )
        if dp.attachement_path:
            opprett_epost_form = OpprettEpostForm([dp.attachement_path])
        else: 
            opprett_epost_form = OpprettEpostForm( list(dp.__getFilePaths__()) )

        context = {'click_count': click_count, 
                    'uttrekk_form': uttrekk_form, 
                    'opprett_epost_form': opprett_epost_form,
                    'data_form': data_form
                }
        messages.info(request, 'Noe gikk galt. Prøve igjen med rigktige data-input')

    return render(request, 'førstelinjekontroll.html',  context)


def salgstrainee_kontroll(request):     
    dp = DataProsesser('Oppfølging Salgstrainee')    
    dp.attachement_path = ''     

    global week_nr
    week_nr = '' # definere tømmet ukker nummer

    file_path = os.path.join(dp.get_download_path(), 'data.xlsx') 
     
    if request.method == 'POST':             
        if 'kontrollperiode_ukenummer' in ''.join(request.POST.dict().keys()):
            st_form = S_UttrekkForm(request.POST) 
            print('Yes we are here!') 
            if st_form.is_valid():                
                st_form.save()      

                print('form :', st_form.cleaned_data)             

                print('click count is ', request.session['click_count'])
                forretnig = st_form.cleaned_data['forretning'] 
                
                
                week_nr = st_form.cleaned_data['kontrollperiode_ukenummer']      

                # Lagre forretning navn som tekst fil -> for neste bruk
                with open('static/forretning.txt.txt', 'w') as f:
                    f.write(forretnig)

                click_count = request.session.get('click_count', 0)  
                click_count += 1  
                request.session['click_count'] = click_count             
                 
                if click_count == 1:
                    os.system('taskkill /f /im msedge.exe')     
                    global browser                
                    browser = powerBI.launchPoweBI(xp.__pbiurl__) 
                    time.sleep(2)

                    #nextcom = LasteOpptilNextCom(browser, xp())    
                    #nextcom.launchNextCom()
                    #time.sleep(7) #tim
                try:     
                    dates = dp.__getdatoeneFra_Uke_fjerdedelnr__(week_nr)
                    print('dates er ', dates)
                    try:
                        powerBI.__setteInnedato__(dates,   xp.__frasalgdato__,  xp.__tildato__)          
                    except:
                        powerBI.__setteInnedato__(dates,  xp.__frasalgdato__,  xp.__tildato__)  

                    powerBI.valg_Forretning('Oppfølging Salgstrainee', forretnig,  xp.__forretning1__)   
                    if not powerBI.selskap_finnes:
                        messages.info(request, f'Valgt selskap: {forretnig} finnes ikke i Power BI')    
                                     
                    if powerBI.selskap_finnes:
                        dp.remove_file()
                        powerBI.__export_Data__(xp.export_paths)        

                                              
                
                except ValueError:
                    pass                    
                    print('Timeout')

                except TimeoutException:
                    messages.info(request, 'Tidsavbrudd: Det tok for lang tid å laste.')  
                
            else:
                #messages.info(request, 'Edge skal slettes')
                messages.info(request, 'Inngangene er feil. Forsøk igjen!')
                #render(request, 'salgstraineekontroll.html')
            
            time.sleep(10)                         
            if os.path.exists(file_path)  and request.session['click_count'] >= 1:
                age_nr = uppdate_list(dp)     
            else:
                age_nr = []       
            form_2 = SalgsTraineeProsessDataForm(age_nr)
            

            if dp.attachement_path:
                print('This path is found :)')
                form_3 = OpprettEpostForm([dp.attachement_path])
            else:
                form_3 = LasteOppNextComForm( list( dp.__getFilePaths__() ) )
            
            #lasteopp = LasteOppForm()
    

        elif 'velg_agentnummer' in ''.join(request.POST.dict()):
            if os.path.exists(file_path) and request.session['click_count'] >= 1:
                age_nr = uppdate_list(dp)     
            else:
                age_nr = []    
            
            if not age_nr:
                messages.info('Vennligst velg riktig selgerene!')    


            form_2 = SalgsTraineeProsessDataForm(age_nr, request.POST)
            
            if form_2.is_valid():
                form_2.save() 
                agent_nr = [form_2.cleaned_data['velg_agentnummer']] 

                

                _, df_filtered = dp.__getprocessedData__()    
                dp.get_kontorol_form(agent_nr, df_filtered)  
                
                dp.fyllutskjemaet(agent_nr)      
                print('---------done------------')
            else:                 
                messages.info(request, 'Feil ingangene. Prøve engang til med riktig ingang')
                 
     
            st_form = S_UttrekkForm()   
            if dp.attachement_path:
                form_3 = LasteOppNextComForm([dp.attachement_path])
            else:
                form_3 = LasteOppNextComForm( list( dp.__getFilePaths__() ) )
            #lasteopp = LasteOppForm()
        elif 'velg_fil' in ''.join( request.POST.dict() ):
            if dp.attachement_path:
                form_3 = LasteOppNextComForm([dp.attachement_path], request.POST)
            else:
                form_3 = LasteOppNextComForm(list(dp.__getFilePaths__()), request.POST)

            if form_3.is_valid():

                #global attachment_path
                attachment_path = form_3.cleaned_data['velg_fil']
                #dp.create_mail(attachment_path)
                if attachment_path and not request.POST.get('get_ansattnavn'):
                    dp.åpne_eksel_fil(attachment_path)
                #if request.POST.get('get_ansattnavn'):   
                click_count = request.session.get('click_count', 0)  
                
                if request.session['click_count'] == 0:
                    os.system('taskkill /f /im msedge.exe')                     
                    browser = powerBI.launchPoweBI(xp.__pbiurl__) 
                    time.sleep(2)
                
                click_count += 1  
                request.session['click_count'] = click_count             
                                
                #global nextcom
                nextcom = LasteOpptilNextCom(browser, xp())                   
                
                nextcom.launchNextCom()
                nextcom.browser.switch_to.window('nextcom')
                time.sleep(7) 

                if request.POST.get('get_ansattnavn'):
                    nextcom.klikk_på_ENTERPRISE(request)      
                    nextcom.klikk_organisasjon(request)
                               
                    nextcom.__switchToiframeMain__()
                    nextcom.__switchToiframeOrganisasjonMenu__()
                    
                    forretning = dp.få_forretning(attachment_path)

                    if forretning:
                        nextcom.klikk_Franchise_kontor(forretning, request)
                        powerBI.browser.switch_to.default_content()

                        nextcom.klikk_personal(request)                  
                
                        nextcom.__switchToiframeMain__()
                        nextcom.__switchToiframeEmployeeMenu__() 
                            
                        #Get the seleger navn fra file ath 
                        file_navn = os.path.split(attachment_path)[1]
                        agent_ = file_navn.split('_')  
                        navn_list = agent_[0].strip(' ').split(' ')
                        emp_id = ' '.join(navn_list[1:]) + ' ' + navn_list[0]  
                         
                        try:
                            nextcom.valg_ansatte_(emp_id)   
                        except TimeoutException:
                            powerBI.browser.switch_to.default_content()
                            nextcom.klikk_personal(request)

                            nextcom.__switchToiframeMain__()
                            nextcom.__switchToiframeEmployeeMenu__()

                            nextcom.klikk_på_Tilbake(xp.__persontilbake__)
                            nextcom.valg_ansatte_(emp_id)     

                        if agent_[0]  not in attachment_path:
                            messages.info(request, f'Det åpent fil er ikke knyttet til {emp_id}' )
                        
                        else:
                            nextcom.klikk_på_salgstrainee(request)   

                            if week_nr:
                                ukke_nr = dp.prepare_NextCom_ansattId_ukenr(attachment_path, week_nr)
                                print('This is the week number', ukke_nr)
                            else:
                                ukke_nr = dp.prepare_NextCom_ansattId_ukenr(attachment_path)
                                print('This is the week number frafilen', ukke_nr)

                            try:
                                nextcom.laste_opp(ukke_nr, attachment_path)
                            except:
                                messages.info(request, 'Salgstrainee plan er ferdig eller ikke opprettet.')
                        
                        print('Selge navn er', attachment_path, navn_list, request.POST.get('get_ansattnavn_st'))
                    else:
                        messages.info(request,'Valgt selskap har ingen registrerte ansatte i NextCom!\
                                                Ta kontakt med Nextom administrator for å melde feil.')

                form_3.save()
            else:
                messages.info(request, 'Feil ingangene. Prøve engang til med riktig ingang.')
            
            st_form = S_UttrekkForm()
            form_2 = SalgsTraineeProsessDataForm()
            #lasteopp = LasteOppForm(ansat_id_navn)
        
        """elif 'velg_ansatt' in ''.join( request.POST.dict() ):
            lasteopp = LasteOppForm(ansat_id_navn, request.POST)
            if lasteopp.is_valid():
                lasteopp.save()        

                emp_id = lasteopp.cleaned_data['velg_ansatt']
                print('employee id: ', emp_id)
                if  emp_id:
                    try:
                        nextcom.valg_ansatte_(emp_id)   
                    except TimeoutException:
                        powerBI.browser.switch_to.default_content()
                        nextcom.klikk_personal(request)

                        nextcom.__switchToiframeMain__()
                        nextcom.__switchToiframeEmployeeMenu__()

                        nextcom.klikk_på_Tilbake(xp.__persontilbake__)
                        nextcom.valg_ansatte_(emp_id)     

                    if dp.__getAgentnavn__(emp_id) not in attachment_path:
                        messages.info(request, f'Det åpent fil er ikke knyttet til {emp_id}' )
                    
                    else:
                        nextcom.klikk_på_salgstrainee(request)   

                        if week_nr:
                            ukke_nr = dp.prepare_NextCom_ansattId_ukenr(attachment_path, week_nr)
                            print('This is the week number', ukke_nr)
                        else:
                            ukke_nr = dp.prepare_NextCom_ansattId_ukenr(attachment_path)
                            print('This is the week number frafilen', ukke_nr)

                        try:
                            nextcom.laste_opp(ukke_nr, attachment_path)
                        except:
                            messages.info(request, 'Salgstrainee plan er ferdig eller ikke opprettet.')

                else:
                    messages.info(request, 'Ansatt er ikke valgt.')

            else:
                messages.info('wowwwwwwwwwwwwwwwwww')

            if os.path.exists(file_path) and request.session['click_count'] >= 1:
                age_nr = uppdate_list(dp)     
            else:
                age_nr = [] 
            
            st_form = S_UttrekkForm()          
            form_2 = SalgsTraineeProsessDataForm(age_nr)

            if dp.attachement_path:
                form_3 = OpprettEpostForm([dp.attachement_path])
            else:
                form_3 = LasteOppNextComForm( list( dp.__getFilePaths__()) ) """
            #lasteopp = LasteOppForm()

    else:
        request.session['click_count'] = 0
        if os.path.exists(file_path) and request.session['click_count'] >= 1:
            age_nr = uppdate_list(dp)     
        else:
            age_nr = [] 
        
        st_form = S_UttrekkForm()          
        form_2 = SalgsTraineeProsessDataForm(age_nr)

        if dp.attachement_path:
            form_3 = OpprettEpostForm([dp.attachement_path])
        else:
            form_3 = LasteOppNextComForm( list( dp.__getFilePaths__()) ) 
        #lasteopp = LasteOppForm()
    #agentnr = request.session['agentnr'] = age_nr
    click_count = request.session['click_count']   
    try:
        context = {'click_count': click_count, 
                    'st_form': st_form, 
                    'form_2': form_2, 
                    'form_3': form_3, 
                    #'lasteopp': lasteopp
                }  
    except:
        if os.path.exists(file_path) and request.session['click_count'] >= 1:
            age_nr = uppdate_list(dp)     
        else:
            age_nr = [] 
        
        st_form = S_UttrekkForm()          
        form_2 = SalgsTraineeProsessDataForm(age_nr)

        if dp.attachement_path:
            form_3 = OpprettEpostForm([dp.attachement_path])
        else:
            form_3 = LasteOppNextComForm(list(dp.__getFilePaths__()))
        #lasteopp = LasteOppForm()
        context = {'click_count': click_count, 
                    'st_form': st_form, 
                    'form_2': form_2, 
                    'form_3': form_3, 
                    #'lasteopp': lasteopp
                }
        
        messages.info(request, 'Noe gikk galt. Prøve igjen med rigktige data-input')
    return render(request, 'salgstraineekontroll.html', context)

