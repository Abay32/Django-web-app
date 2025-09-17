
from django.urls import path
from . import views

urlpatterns = [
    path('første_linje_kontroll/', views.første_linje_kontroll, name='første_linje_kontroll'),    
    path('salgstrainee_kontroll/', views.salgstrainee_kontroll, name= 'salgstrainee_kontroll'),    
    path('', views.home_view, name='home_view'),
    
]
