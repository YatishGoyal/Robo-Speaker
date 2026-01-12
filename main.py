import win32com.client

speaker = win32com.client.Dispatch("SAPI.SpVoice")
print("Welcome To Robo Speaker")
text = input("Enter What You Want Me To Speak: ")
speaker.Speak(text)

