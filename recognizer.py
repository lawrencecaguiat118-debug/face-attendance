import os
import pickle
import warnings

import cv2
import numpy as np

warnings.filterwarnings("ignore", message="pkg_resources is deprecated.*", category=UserWarning)
import face_recognition

IMAGE_EXT = (".jpg", ".jpeg", ".png")
MAX_REF_DIM = 1600


def scan_reference_folder(reference_dir):
    """Return (name, path) for every photo. The name comes from the subfolder
    or from the file name when the photo sits directly in the folder."""
    found = []
    for root, _, files in os.walk(reference_dir):
        for file in sorted(files):
            if not file.lower().endswith(IMAGE_EXT):
                continue
            path = os.path.join(root, file)
            if os.path.abspath(root) == os.path.abspath(reference_dir):
                name = os.path.splitext(file)[0]
            else:
                name = os.path.basename(root)
            found.append((name, path))
    return found


def encode_image(path):
    """Return the face encoding for a photo with exactly one face. Otherwise None."""
    try:
        image = face_recognition.load_image_file(path)
    except Exception as exc:
        print(f"Skipped {path}: failed to load image ({exc})")
        return None
    h, w = image.shape[:2]
    if max(h, w) > MAX_REF_DIM:
        ratio = MAX_REF_DIM / max(h, w)
        image = cv2.resize(image, (int(w * ratio), int(h * ratio)))
    found = face_recognition.face_encodings(image)
    return found[0] if len(found) == 1 else None


def encode_frame(frame_bgr):
    """Return the face encoding for a camera frame with exactly one face. Otherwise None."""
    if frame_bgr is None or frame_bgr.size == 0:
        return None
    rgb = np.ascontiguousarray(frame_bgr[:, :, ::-1])
    found = face_recognition.face_encodings(rgb)
    return found[0] if len(found) == 1 else None


class FaceRecognizer:
    """Identifies faces in video frames.

    References come from the face_reference folder with load()
    or from the database with load_from_db().
    """

    def __init__(self, reference_dir="face_reference", cache_file="encodings.pkl",
                 tolerance=0.5, scale=0.25):
        self.reference_dir = reference_dir
        self.cache_file = cache_file
        self.tolerance = tolerance
        self.scale = scale
        self._refs = ([], [], [])  # ids, names, encodings. Swapped in one step.
        os.makedirs(self.reference_dir, exist_ok=True)

    @property
    def names(self):
        return self._refs[1]

    @property
    def encodings(self):
        return self._refs[2]

    def _load_cache(self):
        if os.path.exists(self.cache_file):
            try:
                with open(self.cache_file, "rb") as f:
                    return pickle.load(f)
            except Exception:
                return {}
        return {}

    def load(self):
        """Folder mode. Encode every photo in the reference folder."""
        cache = self._load_cache()
        fresh = {}
        names, encodings = [], []

        for name, path in scan_reference_folder(self.reference_dir):
            mtime = os.path.getmtime(path)
            cached = cache.get(path)
            if cached and cached["mtime"] == mtime:
                encoding = cached["encoding"]
            else:
                encoding = encode_image(path)
                if encoding is None:
                    print(f"Skipped {path}: need exactly 1 face")
                    continue
            fresh[path] = {"mtime": mtime, "encoding": encoding}
            names.append(name)
            encodings.append(encoding)

        with open(self.cache_file, "wb") as f:
            pickle.dump(fresh, f)

        self._refs = ([None] * len(names), names, encodings)
        print(f"Loaded {len(names)} reference photos for {len(set(names))} people")

    def load_from_db(self, db):
        """Database mode. Read stored encodings."""
        self._refs = db.load_encodings()

    def identify_detailed(self, frame_bgr):
        """Return (person_id, name, (top, right, bottom, left), distance) per face.
        person_id and distance are None when the face is Unknown."""
        if frame_bgr is None or frame_bgr.size == 0:
            return []
        ids, names, known = self._refs
        small = cv2.resize(frame_bgr, (0, 0), fx=self.scale, fy=self.scale)
        rgb = np.ascontiguousarray(small[:, :, ::-1])

        locations = face_recognition.face_locations(rgb)
        encodings = face_recognition.face_encodings(rgb, locations)

        results = []
        inv = 1 / self.scale
        for box, encoding in zip(locations, encodings):
            person_id, name, distance = None, "Unknown", None
            if known:
                distances = face_recognition.face_distance(known, encoding)
                best = int(np.argmin(distances))
                if distances[best] <= self.tolerance:
                    person_id, name, distance = ids[best], names[best], float(distances[best])
            top, right, bottom, left = (int(v * inv) for v in box)
            results.append((person_id, name, (top, right, bottom, left), distance))
        return results

    def identify(self, frame_bgr):
        """Return (name, box) per face. Used by the folder version in main.py."""
        return [(name, box) for _, name, box, _ in self.identify_detailed(frame_bgr)]
