import cv2
import mediapipe as mp
import numpy as np
import threading
import time
from collections import deque
import os
import pygame
from gtts import gTTS

# Import Windows TTS
try:
    import win32com.client
    WINDOWS_TTS_AVAILABLE = True
except ImportError:
    WINDOWS_TTS_AVAILABLE = False
    print("WARNING: Windows TTS not available!")

class HandGestureSpeech:
    def __init__(self):
        # Initialize MediaPipe Hands
        self.mp_hands = mp.solutions.hands
        self.hands = self.mp_hands.Hands(
            static_image_mode=False,
            max_num_hands=1,
            min_detection_confidence=0.7,
            min_tracking_confidence=0.5
        )
        self.mp_draw = mp.solutions.drawing_utils
        
        # Initialize Windows TTS (SAPI)
        self.tts_engine = None
        if WINDOWS_TTS_AVAILABLE:
            try:
                print("Initializing Windows SAPI TTS...")
                self.tts_engine = win32com.client.Dispatch("SAPI.SpVoice")
                
                # Get available voices
                voices = self.tts_engine.GetVoices()
                print(f"Found {voices.Count} voices:")
                for i in range(voices.Count):
                    voice = voices.Item(i)
                    print(f"  {i}: {voice.GetDescription()}")
                
                # Set to female voice (Zira) - comment out the next 4 lines to use male voice instead
                if voices.Count > 1:
                    self.tts_engine.Voice = voices.Item(1)
                    print(f"Using female voice: {voices.Item(1).GetDescription()}")
                else:
                    # Fallback to first voice if only one available
                    self.tts_engine.Voice = voices.Item(0)
                    print(f"Using voice: {voices.Item(0).GetDescription()}")
                
                # Uncomment the next 3 lines to use male voice (David) instead:
                # if voices.Count > 0:
                #     self.tts_engine.Voice = voices.Item(0)
                #     print(f"Using male voice: {voices.Item(0).GetDescription()}")
                    
                print("Windows SAPI TTS initialized successfully!")
            except Exception as e:
                print(f"Error initializing Windows SAPI: {e}")
                self.tts_engine = None
        else:
            print("Windows TTS not available on this system")
        
        # Gesture state management
        self.last_gesture = None
        self.last_spoken_time = 0
        self.cooldown = 0.8  # seconds
        
        # For gesture stability: require 3 consecutive frames
        self.gesture_buffer = deque(maxlen=3)
        
        # Gesture to speech mapping
        self.gesture_speech_map = {
            "Open Palm": "Halo Kak! Salam kenal ya!",
            "Fist": "Semangat 45! UTDI Jaya!",
            "Index Only": "Kamu cocok banget masuk UTDI!",
            "Peace": "Kuliah asik? Ya di UTDI dong!",
            "Thumbs Up": "Mantap! Pilihan cerdas masa depan!",
            "Call Me": "Hubungi kami buat info lanjut!",
            "Metal": "UTDI Keren Abis Bro!",
            "Gun": "Daftar UTDI sekarang juga!",
            "Pinky": "Janji sukses bareng UTDI!",
            "Three": "Tiga keunggulan: Cepat, Kerja, Karir!"
        }
        
        # For FPS calculation
        self.prev_time = time.time()
        self.fps = 0
        
        # Initialize Pygame Mixer for gTTS playback
        try:
            pygame.mixer.init()
        except Exception as e:
            print(f"Warning: Could not initialize Pygame mixer: {e}")

    def speak(self, text):
        """Speak text using gTTS (Indonesian) or fallback to Windows SAPI"""
        # Try gTTS (ID) first
        try:
            print(f"Generating speech (ID): '{text}'")
            tts = gTTS(text=text, lang='id')
            
            # Use unique filename to avoid collision
            filename = f"speech_{int(time.time()*1000)}.mp3"
            tts.save(filename)
            
            # Play audio
            pygame.mixer.music.load(filename)
            pygame.mixer.music.play()
            
            # Wait for playback to finish
            while pygame.mixer.music.get_busy():
                pygame.time.Clock().tick(10)
                
            pygame.mixer.music.unload()
            try:
                os.remove(filename)
            except:
                pass
            
            print("Speech completed (gTTS)")
            return True
            
        except Exception as e:
            print(f"gTTS failed (likely no internet): {e}")
            print("Fallback to Windows SAPI...")
            
            if self.tts_engine is None:
                print(f"Cannot speak: SAPI TTS engine not initialized")
                return False
                
            try:
                self.tts_engine.Speak(text)
                print("Speech completed (SAPI)")
                return True
            except Exception as e:
                print(f"Error speaking text: {e}")
                return False

    def change_voice(self, voice_index):
        """Change TTS voice"""
        if self.tts_engine is None:
            print("TTS engine not available")
            return False
            
        try:
            voices = self.tts_engine.GetVoices()
            if 0 <= voice_index < voices.Count:
                self.tts_engine.Voice = voices.Item(voice_index)
                print(f"Voice changed to: {voices.Item(voice_index).GetDescription()}")
                return True
            else:
                print(f"Invalid voice index: {voice_index}")
                return False
        except Exception as e:
            print(f"Error changing voice: {e}")
            return False

    def is_finger_extended(self, landmarks, handedness, finger_name):
        """
        Determine if a finger is extended based on MediaPipe landmarks.
        Rules:
        - For index, middle, ring, pinky: tip.y < pip.y (y increases downward)
        - For thumb: depends on handedness
          Right hand: thumb tip.x < ip.x (thumb extends to the left)
          Left hand: thumb tip.x > ip.x (thumb extends to the right)
        """
        # Landmark indices
        finger_tips = {'thumb': 4, 'index': 8, 'middle': 12, 'ring': 16, 'pinky': 20}
        finger_pips = {'thumb': 3, 'index': 6, 'middle': 10, 'ring': 14, 'pinky': 18}
        finger_ips = {'thumb': 2}  # For thumb IP joint
        
        tip_idx = finger_tips[finger_name]
        if finger_name == 'thumb':
            ip_idx = finger_ips['thumb']
            tip = landmarks[tip_idx]
            ip = landmarks[ip_idx]
            
            # Check handedness
            is_right_hand = handedness.classification[0].label == 'Right'
            
            if is_right_hand:
                # Right hand: thumb extended when tip is to the left of IP
                return tip.x < ip.x - 0.02  # Add small margin for stability
            else:
                # Left hand: thumb extended when tip is to the right of IP
                return tip.x > ip.x + 0.02
        else:
            # For other fingers: extended when tip is above PIP (smaller y value)
            pip_idx = finger_pips[finger_name]
            tip = landmarks[tip_idx]
            pip = landmarks[pip_idx]
            return tip.y < pip.y - 0.02  # Add margin for stability

    def classify_gesture(self, landmarks, handedness):
        """Classify hand gesture based on finger states"""
        # Get finger states
        fingers = {}
        finger_names = ['thumb', 'index', 'middle', 'ring', 'pinky']
        
        for finger in finger_names:
            fingers[finger] = self.is_finger_extended(landmarks, handedness, finger)
        
        # Classify based on rules
        # Classify based on rules
        # Helper for checking multiple fingers
        def check_fingers(active_fingers):
            # active_fingers is a list of finger names that should be OPEN
            # All others should be CLOSED
            for f in finger_names:
                if f in active_fingers:
                    if not fingers[f]: return False
                else:
                    if fingers[f]: return False
            return True

        # 1. Open Palm (All open)
        if all(fingers.values()):
            return "Open Palm"
        
        # 2. Fist (All closed)
        elif not any(fingers.values()):
            return "Fist"
            
        # 3. Call Me (Thumb + Pinky)
        elif check_fingers(['thumb', 'pinky']):
            return "Call Me"
            
        # 4. Metal (Index + Pinky)
        elif check_fingers(['index', 'pinky']):
            return "Metal"
            
        # 5. Gun (Thumb + Index)
        elif check_fingers(['thumb', 'index']):
            return "Gun"
            
        # 6. Three (Index + Middle + Ring)
        elif check_fingers(['index', 'middle', 'ring']):
            return "Three"

        # 7. Peace (Index + Middle)
        elif check_fingers(['index', 'middle']):
            return "Peace"

        # 8. Index Only
        elif check_fingers(['index']):
            return "Index Only"

        # 9. Pinky Only
        elif check_fingers(['pinky']):
            return "Pinky"

        # 10. Thumbs Up (Thumb only + upright check)
        elif check_fingers(['thumb']):
            # Optional: Check if thumb is pointing upward
            mcp_indices = [5, 9, 13, 17]  # MCP joints
            palm_y = sum(landmarks[i].y for i in mcp_indices) / len(mcp_indices)
            thumb_tip_y = landmarks[4].y
            
            if thumb_tip_y < palm_y - 0.05:
                return "Thumbs Up"
            else:
                return None
        
        else:
            return None

    def process_frame(self, frame):
        """Process a single frame and return annotated frame with gesture"""
        # Convert to RGB for MediaPipe
        rgb_frame = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
        results = self.hands.process(rgb_frame)
        
        current_gesture = None
        
        if results.multi_hand_landmarks and results.multi_handedness:
            for hand_landmarks, handedness in zip(results.multi_hand_landmarks, results.multi_handedness):
                # Draw hand landmarks
                self.mp_draw.draw_landmarks(
                    frame, hand_landmarks, self.mp_hands.HAND_CONNECTIONS,
                    self.mp_draw.DrawingSpec(color=(0, 255, 0), thickness=2, circle_radius=3),
                    self.mp_draw.DrawingSpec(color=(255, 0, 0), thickness=2)
                )
                
                # Get gesture classification
                gesture = self.classify_gesture(hand_landmarks.landmark, handedness)
                current_gesture = gesture
                
                # Draw bounding box
                h, w, _ = frame.shape
                x_coords = [lm.x * w for lm in hand_landmarks.landmark]
                y_coords = [lm.y * h for lm in hand_landmarks.landmark]
                x_min, x_max = int(min(x_coords)), int(max(x_coords))
                y_min, y_max = int(min(y_coords)), int(max(y_coords))
                
                # Add padding
                padding = 20
                x_min = max(0, x_min - padding)
                y_min = max(0, y_min - padding)
                x_max = min(w, x_max + padding)
                y_max = min(h, y_max + padding)
                
                # Display speech text instead of gesture name
                if gesture:
                    speech_text = self.gesture_speech_map.get(gesture, "")
                    
                    # Draw flashy bounding box
                    cv2.rectangle(frame, (x_min, y_min), (x_max, y_max), (255, 0, 255), 3)
                    
                    # Create a subtitle bar at the bottom
                    overlay = frame.copy()
                    cv2.rectangle(overlay, (0, h-80), (w, h), (0, 0, 0), -1)
                    frame = cv2.addWeighted(overlay, 0.6, frame, 0.4, 0)
                    
                    # Calculate text size to center it
                    font = cv2.FONT_HERSHEY_DUPLEX
                    scale = 0.8
                    thickness = 2
                    (text_width, text_height), _ = cv2.getTextSize(speech_text, font, scale, thickness)
                    
                    text_x = (w - text_width) // 2
                    text_y = h - 30
                    
                    # Draw text with shadow/outline for readability
                    cv2.putText(frame, speech_text, (text_x+2, text_y+2), 
                               font, scale, (0, 0, 0), thickness+1)
                    cv2.putText(frame, speech_text, (text_x, text_y), 
                               font, scale, (0, 255, 255), thickness)
        
        # Add gesture to buffer for stability
        self.gesture_buffer.append(current_gesture)
        
        # Check if we have consistent gesture (3 frames in a row)
        stable_gesture = None
        if len(self.gesture_buffer) == 3:
            if all(g == self.gesture_buffer[0] for g in self.gesture_buffer) and self.gesture_buffer[0] is not None:
                stable_gesture = self.gesture_buffer[0]
        
        # Handle TTS with cooldown
        current_time = time.time()
        if (stable_gesture and 
            stable_gesture != self.last_gesture and 
            current_time - self.last_spoken_time > self.cooldown):
            speech_text = self.gesture_speech_map.get(stable_gesture, "")
            if speech_text:
                # Create a new thread to handle speech so it doesn't block the UI
                speech_thread = threading.Thread(target=self.speak, args=(speech_text,))
                speech_thread.daemon = True
                speech_thread.start()
                
                self.last_spoken_time = current_time
                self.last_gesture = stable_gesture
        
        # Calculate and display FPS
        current_time = time.time()
        self.fps = 1 / (current_time - self.prev_time) if current_time > self.prev_time else 0
        self.prev_time = current_time
        
        cv2.putText(frame, f"FPS: {int(self.fps)}", (10, 30), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.8, (255, 0, 0), 2)
        
        if stable_gesture:
            speech_text = self.gesture_speech_map.get(stable_gesture, "")
            cv2.putText(frame, f"Detected: {speech_text}", (10, 60), 
                       cv2.FONT_HERSHEY_SIMPLEX, 0.8, (0, 255, 0), 2)
        
        return frame

    def run(self):
        """Main loop"""
        cap = cv2.VideoCapture(0)
        
        if not cap.isOpened():
            print("Error: Could not open webcam")
            return
            
        # Create named window and set to fullscreen
        window_name = 'Hand Gesture Speech Recognition'
        cv2.namedWindow(window_name, cv2.WINDOW_NORMAL)
        cv2.setWindowProperty(window_name, cv2.WND_PROP_FULLSCREEN, cv2.WINDOW_FULLSCREEN)
        
        print("Press ESC to exit")
        
        while True:
            ret, frame = cap.read()
            if not ret:
                break
                
            # Flip the frame horizontally to remove mirror effect
            frame = cv2.flip(frame, 1)
            
            # Process frame
            processed_frame = self.process_frame(frame)
            
            # Display frame
            cv2.imshow(window_name, processed_frame)
            
            # Exit on ESC
            key = cv2.waitKey(1) & 0xFF
            if key == 27:  # ESC key
                break
        
        # Cleanup
        cap.release()
        cv2.destroyAllWindows()
        
        print("Program terminated")


if __name__ == "__main__":
    print("=== Hand Gesture to Speech System ===")
    
    # Test Windows SAPI directly
    if WINDOWS_TTS_AVAILABLE:
        try:
            print("Testing Windows SAPI...")
            test_tts = win32com.client.Dispatch("SAPI.SpVoice")
            test_tts.Speak("Test suara sistem")
            print("Windows SAPI test completed successfully!")
        except Exception as e:
            print(f"Windows SAPI test failed: {e}")
    else:
        print("Windows TTS not available!")
        exit(1)
    
    print("\n=== Starting Application ===")
    
    # Create application
    app = HandGestureSpeech()
    
    # Test application TTS
    print("Testing application TTS...")
    app.speak("Sistem Pengenalan Gestur Tangan Siap Digunakan")
    
    # Ask for voice preference
    if app.tts_engine:
        try:
            voices = app.tts_engine.GetVoices()
            if voices.Count > 1:
                print(f"\nAvailable voices:")
                for i in range(voices.Count):
                    voice = voices.Item(i)
                    desc = voice.GetDescription()
                    print(f"  {i}: {desc}")
                
                print("Using default voice (0: David - Male). To change, modify the code.")
                # Uncomment the next lines if you want to choose voice interactively:
                # choice = input(f"Choose voice (0-{voices.Count-1}, or press Enter for default): ").strip()
                # if choice.isdigit():
                #     voice_idx = int(choice)
                #     if app.change_voice(voice_idx):
                #         app.speak("Suara telah diubah")
        except Exception as e:
            print(f"Error in voice selection: {e}")
    
    # Run the main application
    app.run()