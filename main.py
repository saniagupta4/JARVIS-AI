import win32com.client
import speech_recognition as sr
import webbrowser
import os
import datetime
import random
import re
from config import apikey
from openai import OpenAI
client = OpenAI(api_key=apikey)

speaker = win32com.client.Dispatch("SAPI.SpVoice")

# --- GLOBAL CHAT STRING ---
chat_history = ""

def chat_with_jarvis(query):
    global chat_history

    # Add your text into conversation history:
    chat_history += f"User: {query}\nJarvis: "

    try:
        response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role": "system", "content": "You are Jarvis, an intelligent helpful desktop AI assistant."},
                {"role": "user", "content": chat_history}
            ],
            temperature=0.7,
            max_tokens=300
        )

        reply = response.choices[0].message.content

        # Add Jarvis reply to history
        chat_history += reply + "\n"

        print("Jarvis:", reply)
        speaker.Speak(reply)

        return reply

    except Exception as e:
        print("Chat error:", e)
        return ""



# -------- SAFE FILENAME ----------
def safe_filename(name):
    return re.sub(r'[<>:"/\\|?*]', "_", name)


# -------- AI FUNCTION ----------
def ai(prompt):
    text = f"OpenAI response for prompt: {prompt}\n******************\n\n"

    try:
        response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[{"role": "user", "content": prompt}],
            temperature=0.7,
            max_tokens=256
        )

        reply = response.choices[0].message.content
        print(reply)
        text += reply

        if not os.path.exists("Openai"):
            os.mkdir("Openai")

        # Safe filename from prompt
        filename = safe_filename(prompt[:40]) + ".txt"
        filepath = os.path.join("Openai", filename)

        # Save the file
        with open(filepath, "w", encoding="utf-8") as f:
            f.write(text)

        # -------- Auto-open file ----------
        os.startfile(filepath)

        # OPTIONAL: Speak the answer (uncomment)
        # speaker.Speak(reply)

    except Exception as e:
        print("AI Function Error:", e)



# -------- TAKE COMMAND ----------
def takecommand():
    r = sr.Recognizer()
    with sr.Microphone() as source:
        print("Listening...")
        audio = r.listen(source)

        try:
            print("Recognizing...")
            query = r.recognize_google(audio, language="en-IN")
            print(f"User said: {query}")
            return query.lower()
        except Exception as e:
            print("Some Error Occurred:", e)
            return ""



# -------- MAIN LOOP ----------
while True:
    speaker.Speak("I am your desktop AI, how can I help you ma'am?")

    while True:
        text = takecommand()

        # ----- WEBSITE OPENING -----
        sites = [
            ["youtube", "https://www.youtube.com"],
            ["netflix", "https://www.netflix.com"],
            ["google", "https://www.google.com"]
        ]

        for site in sites:
            if f"open {site[0]}" in text:
                speaker.Speak(f"Opening {site[0]}, ma'am...")
                webbrowser.open(site[1])

        if "stop" in text:
            speaker.Speak("Okay, stopping.")
            break

        # ----- OPEN VIDEO -----
        if "open video" in text:
            speaker.Speak("Opening the YouTube video, ma'am...")
            videopath = r"C:\Users\KIIT0001\Downloads\YOUTUBE\part-3.mp4"
            os.startfile(videopath)

        # ----- TELL TIME -----
        if "the time" in text:
            strfTime = datetime.datetime.now().strftime("%H:%M:%S")
            speaker.Speak(f"Ma'am, the time is {strfTime}")

        # ----- OPEN WHATSAPP -----
        if "open whatsapp" in text:
            speaker.Speak("Opening WhatsApp, ma'am...")
            os.system("start whatsapp:")

        # ----- AI FEATURE -----
        if "using artificial intelligence" in text:
            speaker.Speak("Generating answer using artificial intelligence, ma'am...")
            ai(prompt=text)
        if "jarvis" in text:
            text = text.replace("jarvis", "").strip()
            chat_with_jarvis(text)
