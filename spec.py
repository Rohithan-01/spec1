import speech_recognition as sr
import pyttsx3
import datetime
import pythoncom
import win32com.client
import cv2
import os
import threading
import pyautogui
import time
import subprocess
import feedparser
import random

DEFAULT_PPT_PATH = r"C:\Users\Rohithan\OneDrive\Documents\Final_year_project[3].pptx"
camera_running = False
cam = None
current_frame = None

# Text-to-speech
def spec_speak(text):
    engine = pyttsx3.init()
    voices = engine.getProperty('voices')
    selected_voice = None
    for voice in voices:
        if "zira" in voice.name.lower():
            selected_voice = voice.id
            break
    if not selected_voice:
        for voice in voices:
            if "female" in voice.name.lower():
                selected_voice = voice.id
                break
    if not selected_voice and len(voices) > 0:
        selected_voice = voices[0].id
    engine.setProperty('voice', selected_voice)
    engine.setProperty('rate', 190)
    engine.setProperty('volume', 1.0)
    engine.say(text)
    engine.runAndWait()

# Speech recognition
def spec_listen(prompt=None, phrase_time_limit=7, timeout=None):
    if prompt:
        spec_speak(prompt)
    recognizer = sr.Recognizer()
    with sr.Microphone() as source:
        print("Listening...")
        try:
            audio = recognizer.listen(source, phrase_time_limit=phrase_time_limit, timeout=timeout)
        except Exception:
            return ""
    try:
        command = recognizer.recognize_google(audio)
        print(f"You said: {command}")
        return command.lower()
    except sr.UnknownValueError:
        spec_speak("Sorry, I didn't catch that. Can you say it again?")
        return ""
    except sr.RequestError:
        spec_speak("My voice service is down.")
        return ""

# Face Mood Detection and Music play demo
def classify_emotion(face_img):
    # Placeholder for real model - random emotion select for demo
    return random.choice(["happy", "sad", "neutral"])

def play_music(mood):
    # Placeholder music player demo - add your actual music playing code here
    spec_speak(f"Playing {mood} music for you.")

def face_mood_recognition():
    face_cascade = cv2.CascadeClassifier(cv2.data.haarcascades + 'haarcascade_frontalface_default.xml')
    cap = cv2.VideoCapture(0)
    spec_speak("Starting face mood recognition. Please look at the camera.")

    while True:
        ret, frame = cap.read()
        if not ret:
            spec_speak("Camera not accessible.")
            break

        gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
        faces = face_cascade.detectMultiScale(gray, 1.3, 5)

        for (x, y, w, h) in faces:
            face_img = gray[y:y+h, x:x+w]
            emotion = classify_emotion(face_img)
            cv2.putText(frame, f"Mood: {emotion}", (x, y-10),
                        cv2.FONT_HERSHEY_SIMPLEX, 0.9, (255, 0, 0), 2)
            cv2.rectangle(frame, (x,y), (x+w, y+h), (255,0,0), 2)

            play_music(emotion)
            spec_speak(f"I detected you are feeling {emotion}. Enjoy your music!")
            cap.release()
            cv2.destroyAllWindows()
            return

        cv2.imshow("Mood Recognition - Look at the camera", frame)
        if cv2.waitKey(1) & 0xFF == ord('q'):
            break

    cap.release()
    cv2.destroyAllWindows()

# Tech news updates fetching via RSS
def get_tech_updates_rss():
    rss_url = "https://techcrunch.com/feed/"

    try:
        feed = feedparser.parse(rss_url)
        entries = feed.entries[:10]  # Top 10 news
        if not entries:
            spec_speak("Sorry, I couldn't find any tech news right now.")
            return

        spec_speak("Here are today's top 10 technology news headlines.")
        for i, entry in enumerate(entries, start=1):
            title = entry.title
            spec_speak(f"Update {i}: {title}")
    except Exception as e:
        spec_speak("Sorry, I failed to fetch tech news.")
        print("Error fetching RSS news:", e)

# Other essential functions (camera, ppt, notepad, typing) - shortened for clarity
def take_photo():
    global current_frame
    if current_frame is None:
        spec_speak("I can't find the camera frame to take a photo.")
        return
    if not os.path.exists("images"):
        os.makedirs("images")
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"images/photo_{timestamp}.png"
    cv2.imwrite(filename, current_frame)
    spec_speak(f"Photo saved as {filename}")

def camera_session():
    global camera_running, cam, current_frame
    cam = cv2.VideoCapture(0)
    if not cam.isOpened():
        spec_speak("I cannot access the camera.")
        camera_running = False
        return
    spec_speak("Camera is now open. Say 'take photo' or 'close camera' to exit.")
    while camera_running:
        ret, frame = cam.read()
        if not ret:
            spec_speak("Failed to capture video frame.")
            break
        current_frame = frame
        cv2.imshow("Camera Mode", frame)
        if cv2.waitKey(1) & 0xFF == ord('q'):
            camera_running = False
            break
        command = spec_listen(phrase_time_limit=3, timeout=3)
        if "take photo" in command:
            take_photo()
        elif "close camera" in command:
            spec_speak("Closing camera as per your command.")
            camera_running = False
            break
    cam.release()
    cv2.destroyAllWindows()
    spec_speak("Camera closed.")

class SpecPPTController:
    def __init__(self):
        self.ppt_app = None
        self.presentation = None
        self.slideshow = None
        self.slideshow_running = False

    def open_ppt(self, file_path=DEFAULT_PPT_PATH):
        pythoncom.CoInitialize()
        try:
            self.ppt_app = win32com.client.Dispatch("PowerPoint.Application")
            self.ppt_app.Visible = True
            self.presentation = self.ppt_app.Presentations.Open(file_path)
            spec_speak(f"PowerPoint opened: {file_path}")
            return True
        except Exception as e:
            spec_speak("Could not open the presentation. Check file path or PowerPoint.")
            print("Error opening PowerPoint:", e)
            return False

    def start_slideshow(self):
        if not self.presentation:
            spec_speak("No presentation is opened.")
            return False
        try:
            self.slideshow = self.presentation.SlideShowSettings.Run()
            self.slideshow_running = True
            spec_speak("Slide show started.")
            return True
        except Exception as e:
            spec_speak("Failed to start the slide show.")
            print("Error starting slideshow:", e)
            return False

    def next_slide(self):
        if not self.slideshow_running:
            spec_speak("Slide show is not running.")
            return False
        try:
            win = self.ppt_app.SlideShowWindows(1)
            win.View.Next()
            spec_speak("Moved to the next slide.")
            return True
        except Exception as e:
            spec_speak("Cannot move to the next slide.")
            print("Error moving next slide:", e)
            return False

    def previous_slide(self):
        if not self.slideshow_running:
            spec_speak("Slide show is not running.")
            return False
        try:
            win = self.ppt_app.SlideShowWindows(1)
            win.View.Previous()
            spec_speak("Moved to the previous slide.")
            return True
        except Exception as e:
            spec_speak("Cannot move to the previous slide.")
            print("Error moving previous slide:", e)
            return False

ppt_controller = SpecPPTController()

def open_notepad():
    spec_speak("Opening Notepad.")
    subprocess.Popen(['notepad.exe'])
    time.sleep(1.5)

def spec_assistant():
    global camera_running
    spec_speak("Hello, I am Spec. How can I help you today?")
    while True:
        command = spec_listen()
        if not command:
            continue

        if "start typing" in command:
            open_notepad()
            spec_speak("Start speaking to type into Notepad. Say 'stop typing' to finish.")
            while True:
                text = spec_listen(prompt="Speak now to type in Notepad", phrase_time_limit=6)
                if "stop typing" in text:
                    spec_speak("Stopped typing into Notepad.")
                    break
                if text:
                    pyautogui.typewrite(text + "\n")
                    spec_speak("Typed your words into Notepad.")

        elif "detect my mood" in command or "recognize my mood" in command:
            face_mood_recognition()

        elif "tech updates" in command or "technology news" in command:
            get_tech_updates_rss()

        elif "open camera" in command or "start camera" in command:
            if not camera_running:
                camera_running = True
                threading.Thread(target=camera_session, daemon=True).start()
            else:
                spec_speak("Camera is already running.")

        elif "open notepad" in command:
            open_notepad()

        elif "open ppt" in command or "open powerpoint" in command:
            if ppt_controller.open_ppt():
                spec_speak("Would you like me to start the slideshow now?")
                ans = spec_listen()
                if "yes" in ans or "start" in ans:
                    ppt_controller.start_slideshow()
                else:
                    spec_speak("Okay, slideshow not started.")
            else:
                spec_speak("Could not open the presentation.")

        elif "start slideshow" in command or "start slide show" in command:
            ppt_controller.start_slideshow()

        elif "next slide" in command:
            ppt_controller.next_slide()

        elif "previous slide" in command:
            ppt_controller.previous_slide()

        elif "time" in command:
            now = datetime.datetime.now()
            spec_speak(f"The current time is {now.strftime('%I:%M %p')}")

        elif "date" in command:
            today = datetime.date.today()
            spec_speak(f"Today's date is {today.strftime('%B %d, %Y')}")

        elif "exit" in command or "quit" in command:
            spec_speak("Goodbye!")
            if camera_running:
                camera_running = False
            if ppt_controller.presentation:
                try:
                    ppt_controller.presentation.Close()
                except Exception:
                    pass
            if ppt_controller.ppt_app:
                try:
                    ppt_controller.ppt_app.Quit()
                except Exception:
                    pass
            break

        else:
            spec_speak("Sorry, I cannot do that yet.")

if __name__ == "__main__":
    spec_assistant()
