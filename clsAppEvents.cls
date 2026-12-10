VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsAppEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Hooks the slide show events to open/close the Edge windows
' over the web frames.
Public WithEvents App As Application

Private Sub App_SlideShowBegin(ByVal Wn As SlideShowWindow)
    WV_OnSlide Wn
End Sub

Private Sub App_SlideShowNextSlide(ByVal Wn As SlideShowWindow)
    WV_OnSlide Wn
End Sub

Private Sub App_SlideShowEnd(ByVal Pres As Presentation)
    WV_OnEnd
End Sub
