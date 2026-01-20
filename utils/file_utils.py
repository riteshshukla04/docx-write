import os
from werkzeug.utils import secure_filename

def allowed_file(filename, allowed_extensions):
    return '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in allowed_extensions

def save_file(file_obj, folder):
    filename = secure_filename(file_obj.filename)
    path = os.path.join(folder, filename)
    file_obj.save(path)
    return path
