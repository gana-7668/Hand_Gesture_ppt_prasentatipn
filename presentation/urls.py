from django.urls import path

from . import views

urlpatterns = [
    path('', views.PresentationListView.as_view(), name='presentation_list'),
    path('upload/', views.upload_presentation, name='upload_presentation'),
    path('start/<int:pk>/', views.start_presentation, name='start_presentation'),
    path('delete/<int:pk>/', views.delete_presentation, name='delete_presentation'),
    path('run/<int:pk>/', views.run_gesture_presentation, name='run_gesture_presentation'),
] 