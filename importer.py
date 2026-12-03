import os
import shutil

import cv2

from recognizer import encode_frame, encode_image, scan_reference_folder


def _safe(name):
    cleaned = "".join(c for c in name if c not in '<>:"/\\|?*').strip()
    return cleaned or "person"


def get_or_create_person(db, full_name):
    """Return the person id. New people get an automatic student number."""
    person = db.get_person_by_name(full_name)
    if person is not None:
        return person["id"]
    return db.add_person(db.next_auto_student_no(), full_name)


def _next_path(reference_dir, full_name, ext):
    folder = os.path.join(reference_dir, _safe(full_name))
    os.makedirs(folder, exist_ok=True)
    n = len(os.listdir(folder)) + 1
    dest = os.path.join(folder, f"{n:03d}{ext}")
    while os.path.exists(dest):
        n += 1
        dest = os.path.join(folder, f"{n:03d}{ext}")
    return dest


def import_reference_folder(db, reference_dir):
    """Create people and face samples from the face_reference folder.
    Photos already in the database are skipped.
    Returns (people_added, photos_added, skipped)."""
    people_added = 0
    photos_added = 0
    skipped = 0

    for name, path in scan_reference_folder(reference_dir):
        rel = os.path.relpath(path, reference_dir)
        if db.has_sample(rel):
            continue
        encoding = encode_image(path)
        if encoding is None:
            skipped += 1
            continue
        person = db.get_person_by_name(name)
        if person is None:
            person_id = db.add_person(db.next_auto_student_no(), name)
            people_added += 1
        else:
            person_id = person["id"]
        db.add_face_sample(person_id, rel, encoding)
        photos_added += 1

    return people_added, photos_added, skipped


def add_photos(db, full_name, image_paths, reference_dir, person_id=None):
    """Copy photos into face_reference/<name>/ and store their encodings.
    The person is created from the name when person_id is None and a photo is usable.
    Returns (added, skipped)."""
    added = 0
    skipped = 0

    for src in image_paths:
        encoding = encode_image(src)
        if encoding is None:
            skipped += 1
            continue
        if person_id is None:
            person_id = get_or_create_person(db, full_name)
        dest = _next_path(reference_dir, full_name, os.path.splitext(src)[1].lower())
        shutil.copy2(src, dest)
        db.add_face_sample(person_id, os.path.relpath(dest, reference_dir), encoding)
        added += 1

    return added, skipped


def add_frame(db, full_name, frame_bgr, reference_dir):
    """Save one camera frame as a reference photo. Returns the person id,
    or None when the frame does not hold exactly one face."""
    encoding = encode_frame(frame_bgr)
    if encoding is None:
        return None
    ok, buffer = cv2.imencode(".jpg", frame_bgr)
    if not ok:
        return None
    person_id = get_or_create_person(db, full_name)
    dest = _next_path(reference_dir, full_name, ".jpg")
    buffer.tofile(dest)
    db.add_face_sample(person_id, os.path.relpath(dest, reference_dir), encoding)
    return person_id
