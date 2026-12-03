import os
import sys
import warnings

import cv2

warnings.filterwarnings("ignore", message="pkg_resources is deprecated.*", category=UserWarning)
import face_recognition

from camera import open_camera

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
REFERENCE_DIR = os.path.join(BASE_DIR, "face_reference")
CAMERA_INDEX = int(os.environ.get("CAMERA_INDEX", "0"))
IMAGE_EXT = (".jpg", ".jpeg", ".png")


def _next_photo_path(folder):
    idx = 1
    while True:
        path = os.path.join(folder, f"{idx:03d}.jpg")
        if not os.path.exists(path):
            return path
        idx += 1


def save_face_sample(folder, frame_bgr):
    """Validate a single face in frame_bgr and save it to folder.

    Returns (success, message, saved_path).
    """
    if frame_bgr is None or frame_bgr.size == 0:
        return False, "No camera frame available.", None
    rgb = cv2.cvtColor(frame_bgr, cv2.COLOR_BGR2RGB)
    faces = face_recognition.face_locations(rgb)
    if len(faces) != 1:
        return False, f"Found {len(faces)} faces. Need exactly 1. Photo not saved.", None

    os.makedirs(folder, exist_ok=True)
    path = _next_photo_path(folder)
    ok_enc, encoded = cv2.imencode(".jpg", frame_bgr)
    if not ok_enc:
        return False, "Failed to encode photo.", None
    with open(path, "wb") as f:
        f.write(encoded.tobytes())
    return True, f"Saved {path}", path


def main():
    if len(sys.argv) < 2:
        print('Usage: python enroll.py "Full Name"')
        return

    name = " ".join(sys.argv[1:]).strip()
    if not name:
        print('Usage: python enroll.py "Full Name"')
        return

    folder = os.path.join(REFERENCE_DIR, name)
    os.makedirs(folder, exist_ok=True)
    count = len([f for f in os.listdir(folder) if f.lower().endswith(IMAGE_EXT)])

    cap = open_camera(CAMERA_INDEX)
    if cap is None:
        print(f"Cannot open system camera (index {CAMERA_INDEX}). Check that the camera is connected and enabled.")
        return

    print("Press SPACE to save a photo. Press q to finish.")
    print("Take 3 to 5 photos with different angles and lighting.")

    while True:
        ok, frame = cap.read()
        if not ok:
            break

        cv2.putText(frame, f"{name}: {count} saved", (10, 25),
                    cv2.FONT_HERSHEY_SIMPLEX, 0.7, (255, 255, 255), 2)
        cv2.imshow("Enroll", frame)

        key = cv2.waitKey(1) & 0xFF
        if key == ord("q"):
            break
        if key == ord(" "):
            ok_save, msg, _ = save_face_sample(folder, frame)
            print(msg)
            if ok_save:
                count += 1

    cap.release()
    cv2.destroyAllWindows()


if __name__ == "__main__":
    main()
