import os

import cv2

from attendance import AttendanceLog
from camera import open_camera
from recognizer import FaceRecognizer

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CAMERA_INDEX = int(os.environ.get("CAMERA_INDEX", "0"))
PROCESS_EVERY_N_FRAMES = 2
CONFIRM_FRAMES = 3


def draw(frame, name, box, marked):
    top, right, bottom, left = box
    if name == "Unknown":
        color = (0, 0, 255)
        label = name
    elif marked:
        color = (0, 200, 0)
        label = f"{name} - Present"
    else:
        color = (0, 200, 255)
        label = name
    cv2.rectangle(frame, (left, top), (right, bottom), color, 2)
    label_top = max(0, bottom - 28)
    cv2.rectangle(frame, (left, label_top), (right, bottom), color, cv2.FILLED)
    cv2.putText(frame, label, (left + 6, max(16, bottom - 8)),
                cv2.FONT_HERSHEY_SIMPLEX, 0.6, (255, 255, 255), 1)


def main():
    recognizer = FaceRecognizer(
        reference_dir=os.path.join(BASE_DIR, "face_reference"),
        cache_file=os.path.join(BASE_DIR, "encodings.pkl"),
    )
    recognizer.load()
    log = AttendanceLog(folder=os.path.join(BASE_DIR, "attendance"))

    cap = open_camera(CAMERA_INDEX)
    if cap is None:
        print(f"Cannot open system camera (index {CAMERA_INDEX}). Check that the camera is connected and enabled.")
        return

    streaks = {}
    results = []
    frame_count = 0
    print("Running. Press q to quit. Press r to reload the reference folder.")

    while True:
        ok, frame = cap.read()
        if not ok:
            break

        if frame_count % PROCESS_EVERY_N_FRAMES == 0:
            results = recognizer.identify(frame)
            seen = {name for name, _ in results if name != "Unknown"}
            streaks = {name: streaks.get(name, 0) + 1 for name in seen}

            for name, count in streaks.items():
                if count >= CONFIRM_FRAMES and log.mark(name):
                    print(f"Marked present: {name}")
        frame_count += 1

        for name, box in results:
            draw(frame, name, box, log.is_marked(name))

        cv2.putText(frame, f"Present today: {len(log.marked)}", (10, 25),
                    cv2.FONT_HERSHEY_SIMPLEX, 0.7, (255, 255, 255), 2)
        cv2.imshow("Attendance", frame)

        key = cv2.waitKey(1) & 0xFF
        if key == ord("q"):
            break
        if key == ord("r"):
            recognizer.load()
            streaks.clear()

    cap.release()
    cv2.destroyAllWindows()


if __name__ == "__main__":
    main()
