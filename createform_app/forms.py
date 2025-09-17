# date_input_app/forms.py
import random
from CreateForm import settings

from collections.abc import Mapping
from typing import Any
from django import forms


from django.core.files.base import File
from django.db.models.base import Model
from django.forms.utils import ErrorList
from .models import Event, SalgstraineeEvent, SalgsTraineeProsessData, Item, Forretning_liste, ProssesData, DataProsesser, HenteDatafraPoweBI

class EventForm(forms.ModelForm):
    
 
    CHOICES = [(item, item) for item in Forretning_liste]#   ('option1', 'Option 1'), ('option2', 'Option 2'), ('option3', 'Option 3')]
    forretning = forms.ChoiceField(choices = CHOICES, 
                                    required = True, 
                                    error_messages={'required': 'Forretning er obligatorisk'}
                                    )
    
    fradato = forms.DateField(required=True,   
                                
                                widget = forms.DateTimeInput( attrs = {'type': 'date'} ),#
                                #input_formats=settings.DATE_INPUT_FORMATS,
                                error_messages = {'required': 'Fradato felten er obligatorisk' },                                  
                                  )
    
    tildato = forms.DateTimeField(required=True, 
                                  #input_formats=settings.DATE_INPUT_FORMATS,
                                  widget=forms.DateTimeInput(attrs={'type': 'date'}),
                                  error_messages = {'required': 'Tildato felten er obligatorisk'}
                                  )   
    
     
    class Meta:
        model = Event
        fields = ('fradato', 'tildato', 'forretning')
        
class S_UttrekkForm(forms.ModelForm):
    CHOICES = [(item, item) for item in Forretning_liste]#   ('option1', 'Option 1'), ('option2', 'Option 2'), ('option3', 'Option 3')]
    forretning = forms.ChoiceField(choices = CHOICES, 
                                    required = True, 
                                    error_messages={'required': 'Forretning er obligatorisk'})
    
    CHOICES = [(item, item) for item in DataProsesser('Oppfølging Salgstrainee').week_year_list()]    
    kontrollperiode_ukenummer = forms.ChoiceField(
                                choices = CHOICES, 
                                required = True, 
                                error_messages={'required': 'Ukenummer feltet er obligatorisk'}
                                )
    class Meta:
        model = SalgstraineeEvent
        fields = ('kontrollperiode_ukenummer','forretning', ) 

class ProsessDataForm(forms.ModelForm ):

    def __init__(self, round_list:list=[], *args, **kwargs):
        super(ProsessDataForm, self).__init__(*args, **kwargs)     
        self.CHOICE = tuple([(i, i) for i in round_list])
        self.fields['listbox'] = forms.MultipleChoiceField(choices=self.CHOICE, 
                                    widget=forms.CheckboxSelectMultiple(),
                                    required=True, 
                                    error_messages={'required': 'Velg Agent navn/nr'}
                                    )
    listbox = forms.MultipleChoiceField()
    class Meta:
        model = ProssesData
        fields = ('listbox', )
    
class SalgsTraineeProsessDataForm(forms.ModelForm ):

    def __init__(self, round_list:list=[], *args, **kwargs):
        super(SalgsTraineeProsessDataForm, self).__init__(*args, **kwargs)     
        self.CHOICE = tuple([(i, i) for i in round_list])
        self.fields['velg_agentnummer'] = forms.ChoiceField(choices=self.CHOICE, 
                                    required=True, 
                                    error_messages={'required': 'Velg agent navn/nr'}
                                    )
    velg_agentnummer = forms.ChoiceField()
    class Meta:
        model = SalgsTraineeProsessData
        fields = ('velg_agentnummer', )

"""class PopupForm(forms.ModelForm ):
    CHOICES = [(item, item) for item in Forretning_liste]#   ('option1', 'Option 1'), ('option2', 'Option 2'), ('option3', 'Option 3')]
    name = forms.ChoiceField(choices = CHOICES, 
                                    required = True, 
                                    error_messages={'required': 'Forretning er obligatorisk'})
    class Meta:
        model = Item
        fields = ('name', )"""

class OpprettEpostForm(forms.ModelForm ):
    def __init__(self, filepath:str='', *args, **kwargs):
        super(OpprettEpostForm, self).__init__(*args, **kwargs)    
     
        self.CHOICE = tuple([(i,i) for i in filepath])
        self.fields['Velg_en_fil'] = forms.ChoiceField(choices=self.CHOICE, 
                                                        required = True, 
                                                        error_messages={'required': 'Velg filen'})
    Velg_en_fil = forms.ChoiceField()
    class Meta:
        model = ProssesData
        fields = ('Velg_en_fil', )

class PopupForm(forms.ModelForm):
    popup_massage = forms.CharField(required = True)
    class Meta:
        model = ProssesData
        exclude = ('velg_en_fil', )
        fields = ('popup_massage', )

class LasteOppNextComForm( forms.ModelForm ): #ansatte_list:list=[],
    def __init__(self, filepath:list=[], *args, **kwargs):
        super(LasteOppNextComForm, self).__init__(*args, **kwargs)    
     
        self.CHOICE = [(i,i) for i in filepath]
        self.fields['velg_fil'] = forms.ChoiceField(choices=self.CHOICE, 
                                                    required = True, 
                                                    error_messages={'required': 'Velg filen'}
                                                    )       
    class Meta:
        model = SalgsTraineeProsessData
        exclude = ('velg_ansatt', )
        fields = ('velg_fil', )

class LasteOppForm(forms.ModelForm):
    def __init__(self, ansatte_list:list=[], *args, **kwargs):
        super(LasteOppForm, self).__init__(*args, *kwargs)

        self.Choice = tuple([(i,i) for i in ansatte_list])
        self.fields['velg_ansatt'] = forms.ChoiceField(choices = self.Choice,
                                                        required = False,
                                                        )
    velg_ansatt = forms.ChoiceField() 
    class Meta:
        model = SalgsTraineeProsessData
        exclude = ('velg_fil', )
        fields = ('velg_ansatt', )
    