import time

import cv2


def open_camera(source=0):
    """Open a camera index or video source, preferring DirectShow on Windows."""
    backends = []
    if isinstance(source, int) and hasattr(cv2, "CAP_DSHOW"):
        backends.append(cv2.CAP_DSHOW)
    backends.append(cv2.CAP_ANY)

    for backend in backends:
        cap = cv2.VideoCapture(source, backend)
        if not cap.isOpened():
            cap.release()
            continue
        if not isinstance(source, int):
            return cap
        for _ in range(5):
            ok, frame = cap.read()
            if ok and frame is not None and frame.size > 0:
                return cap
            time.sleep(0.1)
        cap.release()
    return None
