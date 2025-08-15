from win32com.client import Dispatch

if __name__ == "__main__":
    print('Welcome to Robospeaker 1.0 created by Meenakshi A Dinesh')
    while True:
        x = input('What do you want to speak? : ')
        speaker = Dispatch("SAPI.SpVoice")
        if x == 'exit':
            print('Exiting the program...')
            speaker.Speak("bye bye . Have a nice day")
            break
        speaker.Speak(f"{x}")
