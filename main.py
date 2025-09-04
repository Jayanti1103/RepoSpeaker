import win32com.client

print("WELCOME TO ROBO SPEAKER 2.0, Created by Jayanti :)")

speaker = win32com.client.Dispatch("SAPI.SpVoice")

# List available voices
voices = speaker.GetVoices()
print("\nAvailable Voices:")
for i, v in enumerate(voices):
    print(f"{i}: {v.GetDescription()}")

# Choose a voice
choice = input("\nEnter the number of the voice you want to use: ")
try:
    speaker.Voice = voices[int(choice)]
except:
    print("Invalid choice! Using default voice.")

# Set speech rate
rate = input("Enter speech rate (-10 to +10, 0 = normal): ")
try:
    speaker.Rate = int(rate)
except:
    print("Invalid rate! Using default rate.")

print("\nNow start typing! (Type 'q' to quit)\n")

# Main loop
while True:
    text = input("Enter what you want me to speak: ")
    if text.lower() == "q":
        speaker.Speak("Bye bye friend")
        break
    speaker.Speak(text)