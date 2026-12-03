import glob
import os
import sys
import time

import cv2


def list_camera_indices():
    """Return selectable camera indices as strings, including any Linux /dev/video* devices."""
    indices = {0, 1, 2, 3}
    if sys.platform.startswith("linux"):
        for dev in glob.glob("/dev/video*"):
            suffix = os.path.basename(dev).removeprefix("video")
            if suffix.isdigit():
                indices.add(int(suffix))
    return [str(i) for i in sorted(indices)]


def open_camera(source=0):
    """Open a camera index or video source using the platform-preferred backend."""
    backends = []
    if isinstance(source, int):
        if sys.platform.startswith("win") and hasattr(cv2, "CAP_DSHOW"):
            backends.append(cv2.CAP_DSHOW)
        elif sys.platform.startswith("linux") and hasattr(cv2, "CAP_V4L2"):
            backends.append(cv2.CAP_V4L2)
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
