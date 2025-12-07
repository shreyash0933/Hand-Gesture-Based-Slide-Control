import tkinter
import customtkinter as ctk
from tkinter import filedialog
import os
import tempfile
from PIL import Image, ImageTk
import threading
import queue
import cv2
import mediapipe as mp
import time
import shutil
import io

# --- Optional File Conversion Imports ---
try:
    import fitz
    from pptx import Presentation # type: ignore
    from pptx.enum.shapes import MSO_SHAPE_TYPE # type: ignore
    FILE_CONVERSION_ENABLED = True
except ImportError:
    FILE_CONVERSION_ENABLED = False

# --- Global Queues for Thread-Safe Communication ---
command_queue = queue.Queue()
frame_queue = queue.Queue()

# --- Main Application GUI Class ---
class GesturePresenterApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("Dark")
        self.title("Gesture Presenter - Professional Edition")
        self.geometry("1280x720")

        # --- State Variables ---
        self.slide_images = []
        self.current_slide_index = 0
        self.tk_image = None
        self.temp_dir = tempfile.mkdtemp()
        self.annotations = [[]]
        self.current_drawing_path = None
        self.pointer_pos = (0.5, 0.5)
        self.smooth_pointer_pos = (0.5, 0.5)
        self.pointer_visible = False
        self.is_drawing = False

        # --- UI Layout ---
        self.grid_columnconfigure(0, weight=1); self.grid_rowconfigure(0, weight=1)

        self.main_frame = ctk.CTkFrame(self, fg_color="#000000")
        self.main_frame.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
        
        self.slide_canvas = tkinter.Canvas(self.main_frame, bg="black", highlightthickness=0)
        self.slide_canvas.pack(expand=True, fill="both")
        
        self.camera_label = ctk.CTkLabel(self.main_frame, text="")
        self.camera_label.place(relx=0.99, rely=0.01, anchor="ne")

        self.control_bar = ctk.CTkFrame(self, height=100, fg_color="transparent")
        self.control_bar.grid(row=1, column=0, sticky="ew", padx=10, pady=(0, 10))
        
        self.open_button = ctk.CTkButton(self.control_bar, text="Open File / Folder", command=self.open_file_or_folder, height=40)
        self.open_button.pack(side="left", padx=20, pady=10)
        
        self.start_camera_button = ctk.CTkButton(self.control_bar, text="Start Camera", command=self.start_gesture_control, height=40, state="disabled")
        self.start_camera_button.pack(side="left", padx=20, pady=10)
        
        gestures_text = ("- Point ☝️: Pointer / Draw\n"
                         "- Open Palm 🖐️: Previous Slide\n"
                         "- Fist ✊: Next Slide\n"
                         "- Victory Sign ✌️: Toggle Draw\n"
                         "- Three Fingers 👌: Clear Drawings")
        self.gesture_guide = ctk.CTkLabel(self.control_bar, text=gestures_text, justify="left")
        self.gesture_guide.pack(side="left", padx=20, pady=10)

        self.status_label = ctk.CTkLabel(self.control_bar, text="Status: Welcome!", font=ctk.CTkFont(size=14))
        self.status_label.pack(side="right", padx=20, pady=10)

        self.protocol("WM_DELETE_WINDOW", self.on_closing)
        self.update_loop()

    def on_closing(self):
        if os.path.exists(self.temp_dir): shutil.rmtree(self.temp_dir, ignore_errors=True)
        self.destroy()
        os._exit(0)

    def open_file_or_folder(self):
        # Ask user for a file first
        file_path = filedialog.askopenfilename(
            title="Select a Presentation File (PPTX, PDF, Image)",
            filetypes=(("Presentations", "*.pptx *.pdf *.png *.jpg *.jpeg"), ("All files", "*.*"))
        )

        folder_path = None
        if not file_path:  # If no file chosen, allow folder
            folder_path = filedialog.askdirectory(title="Select Folder Containing Images")

        path = file_path if file_path else folder_path
        if not path:
            self.status_label.configure(text="No file or folder selected.")
            return

        print(f"[DEBUG] Selected path: {path}")  # Debug log
        self.status_label.configure(text="Processing...")
        self.update_idletasks()

        threading.Thread(target=self.process_input_thread, args=(path,), daemon=True).start()

    def process_input_thread(self, path):
        try:
            temp_slide_paths = []

            if os.path.isdir(path):  # Folder case
                print("[DEBUG] Processing folder...")
                temp_slide_paths = sorted([
                    os.path.join(path, f)
                    for f in os.listdir(path)
                    if f.lower().endswith(('.png', '.jpg', '.jpeg'))
                ])

            elif os.path.isfile(path):  # File case
                print(f"[DEBUG] Processing file: {path}")
                if path.lower().endswith(('.png', '.jpg', '.jpeg')):
                    folder = os.path.dirname(path)
                    temp_slide_paths = sorted([
                        os.path.join(folder, f)
                        for f in os.listdir(folder)
                        if f.lower().endswith(('.png', '.jpg', '.jpeg'))
                    ])

                elif FILE_CONVERSION_ENABLED and path.lower().endswith('.pdf'):
                    print("[DEBUG] Converting PDF...")
                    doc = fitz.open(path)
                    for i, page in enumerate(doc):
                        pix = page.get_pixmap(dpi=150)
                        img_path = os.path.join(self.temp_dir, f"slide_{i}.png")
                        pix.save(img_path)
                        temp_slide_paths.append(img_path)
                    doc.close()

                elif FILE_CONVERSION_ENABLED and path.lower().endswith('.pptx'):
                    print("[DEBUG] Converting PPTX...")
                    prs = Presentation(path)
                    for i, slide in enumerate(prs.slides):
                        slide_img = Image.new('RGB', (1920, 1080), color='white')
                        for shape in slide.shapes:
                            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                                picture = shape
                                img_data = Image.open(io.BytesIO(picture.image.blob))
                                pos_x, pos_y = int(picture.left.pt * 1.33), int(picture.top.pt * 1.33)
                                size_x, size_y = int(picture.width.pt * 1.33), int(picture.height.pt * 1.33)
                                if size_x > 0 and size_y > 0:
                                    img_data = img_data.resize((size_x, size_y))
                                    slide_img.paste(img_data, (pos_x, pos_y), img_data if img_data.mode == 'RGBA' else None)
                        img_path = os.path.join(self.temp_dir, f"slide_{i}.png")
                        slide_img.save(img_path)
                        temp_slide_paths.append(img_path)

            if not temp_slide_paths:
                raise ValueError("No valid slides found. Please select images, a folder of images, a PDF, or a PPTX.")

            print(f"[DEBUG] Found {len(temp_slide_paths)} slides")
            self.slide_images = [Image.open(p) for p in temp_slide_paths]
            self.annotations = [[] for _ in self.slide_images]
            self.current_slide_index = 0
            self.after(0, self.finish_file_processing)

        except Exception as e:
            print(f"[ERROR] Processing input failed: {e}")
            self.after(0, lambda: self.status_label.configure(text="Error: Could not process input."))

    def finish_file_processing(self):
        self.draw_canvas()
        self.start_camera_button.configure(state="normal")
        self.status_label.configure(text=f"Loaded {len(self.slide_images)} slides.")

    def draw_canvas(self):
        if not self.slide_images: return
        canvas_width = self.slide_canvas.winfo_width(); canvas_height = self.slide_canvas.winfo_height()
        if canvas_width < 2 or canvas_height < 2: return
        
        self.slide_canvas.delete("all")
        
        img = self.slide_images[self.current_slide_index].copy()
        img.thumbnail((canvas_width, canvas_height), Image.Resampling.LANCZOS)
        x_offset = (canvas_width - img.width) // 2; y_offset = (canvas_height - img.height) // 2
        
        self.tk_image = ImageTk.PhotoImage(img)
        self.slide_canvas.create_image(x_offset, y_offset, image=self.tk_image, anchor="nw")
        
        zone_color = "#00FF00"
        self.slide_canvas.create_rectangle(canvas_width * 0.1, canvas_height * 0.1, canvas_width * 0.9, canvas_height * 0.9, outline=zone_color, width=2, dash=(5, 5))
        
        all_paths_to_draw = self.annotations[self.current_slide_index]
        if self.is_drawing and self.current_drawing_path is not None:
            all_paths_to_draw = self.annotations[self.current_slide_index] + [self.current_drawing_path]

        for path in all_paths_to_draw:
            if len(path) > 1:
                scaled_path = [(p[0] * img.width + x_offset, p[1] * img.height + y_offset) for p in path]
                self.slide_canvas.create_line(scaled_path, fill="red", width=5, capstyle="round", smooth=True)

        if self.pointer_visible:
            px = self.smooth_pointer_pos[0] * img.width + x_offset; py = self.smooth_pointer_pos[1] * img.height + y_offset
            color = "yellow" if self.is_drawing else "red"
            self.slide_canvas.create_oval(px - 8, py - 8, px + 8, py + 8, fill=color, outline="white", width=2)

    def change_slide(self, direction):
        if not self.slide_images: return
        new_index = self.current_slide_index + direction
        if 0 <= new_index < len(self.slide_images):
            self.current_slide_index = new_index
            self.is_drawing = False

    def handle_command(self, data):
        command = data.get("command")
        if command != "pointer_move": self.status_label.configure(text=f"Gesture: {command}")
        
        self.pointer_visible = False

        if command == "next_slide": self.change_slide(1)
        elif command == "prev_slide": self.change_slide(-1)
        elif command == "toggle_draw":
            self.is_drawing = not self.is_drawing
            if self.is_drawing:
                self.current_drawing_path = []
            else:
                if self.current_drawing_path and len(self.current_drawing_path) > 1:
                    self.annotations[self.current_slide_index].append(self.current_drawing_path)
                self.current_drawing_path = None
        elif command == "pointer_move":
            self.pointer_visible = True
            self.pointer_pos = (data.get("x", 0.5), data.get("y", 0.5))
            if self.is_drawing and self.current_drawing_path is not None:
                self.current_drawing_path.append(self.pointer_pos)
        elif command == "clear_annotations":
            self.annotations[self.current_slide_index] = []
            self.current_drawing_path = None

    def start_gesture_control(self):
        self.start_camera_button.configure(state="disabled")
        self.status_label.configure(text="Starting camera...")
        threading.Thread(target=run_gesture_detection, args=(command_queue, frame_queue), daemon=True).start()

    def update_loop(self):
        while not command_queue.empty():
            command_data = command_queue.get_nowait()
            self.handle_command(command_data)
        try:
            frame = frame_queue.get_nowait()
            cam_img = ctk.CTkImage(Image.fromarray(cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)), size=(240, 180))
            self.camera_label.configure(image=cam_img)
        except queue.Empty: pass
        
        smoothing_factor = 0.3
        self.smooth_pointer_pos = (
            self.smooth_pointer_pos[0] * (1 - smoothing_factor) + self.pointer_pos[0] * smoothing_factor,
            self.smooth_pointer_pos[1] * (1 - smoothing_factor) + self.pointer_pos[1] * smoothing_factor
        )
        
        self.draw_canvas()
        self.after(16, self.update_loop)

# --- Standalone Gesture Detection Function ---
def run_gesture_detection(cmd_q, frame_q):
    mp_hands = mp.solutions.hands
    hands = mp_hands.Hands(min_detection_confidence=0.7, min_tracking_confidence=0.7, max_num_hands=1)
    cap = cv2.VideoCapture(0)

    last_gesture_time = 0
    gesture_cooldown = 1.0
    GESTURE_ZONE = (0.1, 0.1, 0.9, 0.9)

    while cap.isOpened():
        success, image = cap.read()
        if not success: continue
        image_flipped = cv2.flip(image, 1); current_time = time.time()
        
        h, w, _ = image_flipped.shape
        zone_x1, zone_y1 = int(w * GESTURE_ZONE[0]), int(h * GESTURE_ZONE[1])
        cv2.rectangle(image_flipped, (zone_x1, zone_y1), (int(w*GESTURE_ZONE[2]), int(h*GESTURE_ZONE[3])), (0, 255, 0), 2)
        
        if frame_queue.qsize() < 2:
            frame_queue.put(cv2.resize(image_flipped, (240, 180)))
        
        image_rgb = cv2.cvtColor(image_flipped, cv2.COLOR_BGR2RGB)
        results = hands.process(image_rgb)
        
        hand_in_zone = False
        if results.multi_hand_landmarks:
            wrist = results.multi_hand_landmarks[0].landmark[0]
            if (GESTURE_ZONE[0] < wrist.x < GESTURE_ZONE[2] and GESTURE_ZONE[1] < wrist.y < GESTURE_ZONE[3]):
                hand_in_zone = True

        if not hand_in_zone: continue

        landmarks = results.multi_hand_landmarks[0].landmark
        is_finger_up = lambda tip, pip: landmarks[tip].y < landmarks[pip].y
        index_up = is_finger_up(8, 6); middle_up = is_finger_up(12, 10); ring_up = is_finger_up(16, 14); pinky_up = is_finger_up(20, 18)
        
        if index_up and not middle_up and not ring_up and not pinky_up:
            index_tip = landmarks[8]
            cmd_q.put({"command": "pointer_move", "x": index_tip.x, "y": index_tip.y})
            
        if current_time - last_gesture_time > gesture_cooldown:
            gesture = "unknown"
            is_fist = not index_up and not middle_up and not ring_up and not pinky_up
            all_fingers_up = index_up and middle_up and ring_up and pinky_up
            is_victory = index_up and middle_up and not ring_up and not pinky_up
            is_three_fingers = index_up and middle_up and ring_up and not pinky_up

            if is_fist: gesture = "next_slide"
            elif all_fingers_up: gesture = "prev_slide"
            elif is_victory: gesture = "toggle_draw"
            elif is_three_fingers: gesture = "clear_annotations"
            
            if gesture != "unknown":
                cmd_q.put({"command": gesture})
                last_gesture_time = current_time

        if cv2.waitKey(1) & 0xFF == 27: break
    cap.release()

# --- Main entry point ---
if __name__ == "__main__":
    app = GesturePresenterApp()
    app.mainloop()
