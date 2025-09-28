import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
from PIL import Image, ImageTk
import threading
import time
import shutil
import os
import json
import cv2

SETTINGS_FILE = "settings.json"

class OpeningPage:
    def __init__(self, root, on_proceed):
        self.root = root
        self.on_proceed = on_proceed
        self.settings = self.load_settings()
        self.pulse_id = None
        self.root.title("SBPI Industry Log - Welcome")
        self.root.geometry("800x600")
        self.root.configure(bg='#f0f0f0')
        self.root.resizable(False, False)

        # Center the window
        self.root.update_idletasks()
        w = self.root.winfo_width()
        h = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (w // 2)
        y = (self.root.winfo_screenheight() // 2) - (h // 2)
        self.root.geometry(f"{w}x{h}+{x}+{y}")

        # Main frame
        main_frame = ttk.Frame(self.root, padding=20)
        main_frame.pack(fill="both", expand=True)

        # Logo
        try:
            logo_path = r"C:\\Users\\lenovo\\OneDrive\\Documents\\sbpi-industry-log\\LOGO.jpeg"
            logo_image = Image.open(logo_path)
            logo_image = logo_image.resize((200, 150), Image.Resampling.LANCZOS)
            self.logo_photo = ImageTk.PhotoImage(logo_image)
            logo_label = ttk.Label(main_frame, image=self.logo_photo, background='#f0f0f0')
            logo_label.pack(pady=20)
        except Exception:
            pass

        # Welcome text
        welcome_label = ttk.Label(main_frame, text="Welcome to SBPI Industry Log",
                                  font=("Segoe UI", 24, "bold"), foreground="#1B5E20", background='#f0f0f0')
        welcome_label.pack(pady=10)

        subtitle_label = ttk.Label(main_frame, text="Manage your industry transactions efficiently",
                                   font=("Segoe UI", 14), background='#f0f0f0')
        subtitle_label.pack(pady=5)

        # Proceed button
        self.proceed_btn = ttk.Button(main_frame, text="Enter Application", command=self.proceed,
                                      style="Accent.TButton")
        self.proceed_btn.pack(pady=20)

        # Update button
        self.update_btn = ttk.Button(main_frame, text="Check for Updates", command=self.check_updates,
                                     style="Accent.TButton")
        self.update_btn.pack(pady=10)

        # Settings button with animation
        self.settings_frame = ttk.Frame(main_frame, style="Card.TFrame")
        self.settings_frame.pack(pady=10)

        self.settings_btn = ttk.Button(self.settings_frame, text="Settings", command=self.open_settings)
        self.settings_btn.pack()

        # Style
        style = ttk.Style()
        style.configure("Accent.TButton", font=("Segoe UI", 12, "bold"), padding=10)
        style.configure("Card.TFrame", background='#ffffff', relief='raised', borderwidth=1)
        style.configure("Toolbutton", font=("Segoe UI", 16))

    def load_settings(self):
        if os.path.exists(SETTINGS_FILE):
            try:
                with open(SETTINGS_FILE, 'r') as f:
                    return json.load(f)
            except Exception:
                pass
        return {"gst_rate": "18", "biometric": False}

    def save_settings_file(self, settings):
        try:
            with open(SETTINGS_FILE, 'w') as f:
                json.dump(settings, f)
        except Exception:
            pass

    def animate_settings(self):
        # Simple animation: change size slightly
        self.pulse_id = None
        def pulse():
            self.pulse_id = self.root.after(500, pulse)
            current_size = self.settings_btn.cget("width")
            if current_size == 3:
                self.settings_btn.config(width=4)
            else:
                self.settings_btn.config(width=3)
        pulse()

    def proceed(self):
        if self.settings.get("biometric", False):
            if not self.authenticate_face():
                return
        if self.pulse_id:
            self.root.after_cancel(self.pulse_id)
        self.root.destroy()
        self.on_proceed()

    def check_updates(self):
        # Placeholder for update check
        # In a real implementation, check a remote URL for version
        messagebox.showinfo("Updates", "Checking for updates...\nNo updates available. You are using the latest version.")

    def open_settings(self):
        settings_win = tk.Toplevel(self.root)
        settings_win.title("Settings")
        settings_win.geometry("400x300")
        settings_win.configure(bg='#f0f0f0')
        settings_win.resizable(False, False)

        # Center
        settings_win.update_idletasks()
        w = settings_win.winfo_width()
        h = settings_win.winfo_height()
        x = (settings_win.winfo_screenwidth() // 2) - (w // 2)
        y = (settings_win.winfo_screenheight() // 2) - (h // 2)
        settings_win.geometry(f"{w}x{h}+{x}+{y}")

        frame = ttk.Frame(settings_win, padding=20)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="Settings", font=("Segoe UI", 18, "bold")).pack(pady=10)

        # Default GST Rate
        gst_frame = ttk.LabelFrame(frame, text="Default GST Rate", padding=10)
        gst_frame.pack(fill="x", pady=10)
        ttk.Label(gst_frame, text="GST %:").pack(side="left", padx=5)
        self.gst_var = tk.StringVar(value=self.settings.get("gst_rate", "18"))
        ttk.Entry(gst_frame, textvariable=self.gst_var, width=10).pack(side="left")

        # Data Backup
        backup_frame = ttk.LabelFrame(frame, text="Data Backup", padding=10)
        backup_frame.pack(fill="x", pady=10)
        ttk.Button(backup_frame, text="Backup Data", command=self.backup_data).pack(side="left", padx=5)
        ttk.Button(backup_frame, text="Restore Data", command=self.restore_data).pack(side="left", padx=5)

        # Biometric option
        bio_frame = ttk.LabelFrame(frame, text="Biometric Authentication", padding=10)
        bio_frame.pack(fill="x", pady=10)

        self.bio_var = tk.BooleanVar(value=self.settings.get("biometric", False))
        ttk.Checkbutton(bio_frame, text="Enable Face Authentication", variable=self.bio_var,
                        command=self.toggle_bio).pack(anchor="w")
        ttk.Button(bio_frame, text="Register Face", command=self.register_face).pack(pady=5)

        ttk.Button(frame, text="Save Settings", command=lambda: self.save_settings(settings_win)).pack(pady=20)

    def toggle_bio(self):
        if self.bio_var.get():
            try:
                import face_recognition
                import pickle
                messagebox.showinfo("Face Authentication", "Face authentication enabled. Camera will be used for login.")
            except ImportError:
                messagebox.showwarning("Missing Library", "face-recognition library is required for face authentication. Please install face-recognition.")
                self.bio_var.set(False)
        else:
            messagebox.showinfo("Face Authentication", "Face authentication disabled.")
        self.settings["biometric"] = self.bio_var.get()

    def register_face(self):
        try:
            import face_recognition
            import pickle
        except ImportError:
            messagebox.showerror("Library Missing", "face-recognition library is required for registration. Please install it.")
            return
        name = simpledialog.askstring("Register Face", "Enter name for face registration:")
        if not name:
            return
        cap = cv2.VideoCapture(0)
        if not cap.isOpened():
            messagebox.showerror("Camera Error", "Unable to access camera.")
            return
        messagebox.showinfo("Register Face", "Look at the camera for 5 seconds to register your face.")
        encodings = []
        start_time = time.time()
        while time.time() - start_time < 5:
            ret, frame = cap.read()
            if ret:
                rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
                faces = face_recognition.face_locations(rgb)
                enc = face_recognition.face_encodings(rgb, faces)
                encodings.extend(enc)
                cv2.imshow('Registering Face', frame)
                cv2.waitKey(1)
        cap.release()
        cv2.destroyAllWindows()
        if encodings:
            avg_encoding = sum(encodings) / len(encodings)
            try:
                with open('known_faces.pkl', 'rb') as f:
                    known_encodings, known_names = pickle.load(f)
            except FileNotFoundError:
                known_encodings = []
                known_names = []
            known_encodings.append(avg_encoding)
            known_names.append(name)
            with open('known_faces.pkl', 'wb') as f:
                pickle.dump((known_encodings, known_names), f)
            messagebox.showinfo("Success", f"Face registered for {name}.")
        else:
            messagebox.showerror("Registration Failed", "No face detected during registration.")

    def save_settings(self, win):
        self.settings["gst_rate"] = self.gst_var.get()
        self.settings["biometric"] = self.bio_var.get()
        self.save_settings_file(self.settings)
        win.destroy()
        messagebox.showinfo("Settings", "Settings saved.")

    def backup_data(self):
        datafile = "industry_log.xlsx"
        if os.path.exists(datafile):
            backup_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Files", "*.xlsx")])
            if backup_path:
                shutil.copy(datafile, backup_path)
                messagebox.showinfo("Backup", f"Data backed up to {backup_path}")
        else:
            messagebox.showwarning("Backup", "No data file found to backup.")

    def restore_data(self):
        datafile = "industry_log.xlsx"
        restore_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
        if restore_path:
            shutil.copy(restore_path, datafile)
            messagebox.showinfo("Restore", f"Data restored from {restore_path}")

    def authenticate_face(self):
        try:
            import face_recognition
            import pickle
        except ImportError:
            messagebox.showerror("Library Missing", "face-recognition library is required for authentication. Please install it.")
            return False
        try:
            with open('known_faces.pkl', 'rb') as f:
                known_face_encodings, known_face_names = pickle.load(f)
        except FileNotFoundError:
            messagebox.showerror("Authentication", "No registered faces found. Please register a face in settings first.")
            return False
        cap = cv2.VideoCapture(0)
        if not cap.isOpened():
            messagebox.showerror("Camera Error", "Unable to access camera.")
            return False
        retries = 3
        for attempt in range(retries):
            messagebox.showinfo("Authentication", f"Attempt {attempt+1}/{retries}: Look at the camera for face recognition.")
            start_time = time.time()
            timeout = 10
            recognized = False
            while time.time() - start_time < timeout and not recognized:
                ret, frame = cap.read()
                if not ret:
                    continue
                rgb_frame = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
                face_locations = face_recognition.face_locations(rgb_frame)
                face_encodings = face_recognition.face_encodings(rgb_frame, face_locations)
                for face_encoding in face_encodings:
                    matches = face_recognition.compare_faces(known_face_encodings, face_encoding)
                    if True in matches:
                        name = known_face_names[matches.index(True)]
                        cap.release()
                        cv2.destroyAllWindows()
                        messagebox.showinfo("Authenticated", f"Welcome, {name}!")
                        return True
                cv2.imshow('Face Authentication', frame)
                if cv2.waitKey(1) & 0xFF == ord('q'):
                    break
            if attempt < retries - 1:
                if not messagebox.askyesno("Retry", "Face not recognized. Try again?"):
                    break
        cap.release()
        cv2.destroyAllWindows()
        messagebox.showerror("Authentication Failed", "Face recognition failed after all attempts.")
        return False

if __name__ == "__main__":
    root = tk.Tk()
    def on_proceed():
        print("Proceeding to main app")
    app = OpeningPage(root, on_proceed)
    root.mainloop()
