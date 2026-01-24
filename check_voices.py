import win32com.client

try:
    speaker = win32com.client.Dispatch("SAPI.SpVoice")
    voices = speaker.GetVoices()
    print(f"Total voices: {voices.Count}")
    for i in range(voices.Count):
        print(f"{i}: {voices.Item(i).GetDescription()}")
except Exception as e:
    print(f"Error: {e}")
