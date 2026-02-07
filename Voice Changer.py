import speech_recognition as sr
import os
import win32com.client

speaker = win32com.client.Dispatch("SAPI.SpVoice")
while 1:
    print("Enter your text :")
    s=input()
    speaker.Speak(s)