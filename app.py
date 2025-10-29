import os
from dotenv import load_dotenv
from flask import Flask, request, send_from_directory
from werkzeug.utils import secure_filename
from process_assignments import create_assignment_doc
from flask_cors import CORS 

load_dotenv()

# --- CRITICAL: GET THIS FROM YOUR FRIEND ---
# Ask your friend for their deployed website's URL.
# This is NOT localhost. It will be something like:
# "https://their-awesome-ui.vercel.app"
# "https://their-project.netlify.app"
FRIENDS_FRONTEND_URL = os.getenv('FRIENDS_FRONTEND_URL')  # set this env var to your friend's frontend URL

# --- Configuration ---
UPLOAD_FOLDER = 'uploads'
OUTPUT_FOLDER = 'outputs'
ALLOWED_EXTENSIONS = {'zip'}

app = Flask(__name__)

# --- UPDATED CORS ---
# This is now very specific. It only allows your friend's
# frontend to make requests to your '/upload' endpoint.
CORS(app, resources={
    r"/upload": {"origins": FRIENDS_FRONTEND_URL}
})

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['OUTPUT_FOLDER'] = OUTPUT_FOLDER

# We don't need a secret key or index route for an API
# We also don't need the 'flash' or 'redirect'

# Helper function
def allowed_file(filename):
    return '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

@app.route('/upload', methods=['POST'])
def upload_file():
    # We must create the folders on the server (they are temporary)
    os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
    os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)
    
    if 'file' not in request.files:
        return {"error": "No file part in the request"}, 400
    
    file = request.files['file']
    
    if file.filename == '':
        return {"error": "No selected file"}, 400

    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename) # type: ignore
        zip_input_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        
        doc_output_name = f"processed_{os.path.splitext(filename)[0]}.docx"
        doc_output_path = os.path.join(app.config['OUTPUT_FOLDER'], doc_output_name)
        
        # 1. Save the zip
        file.save(zip_input_path)
        
        # 2. Run your script
        try:
            create_assignment_doc(zip_input_path, doc_output_path)
        except Exception as e:
            return {"error": f"Error during processing: {e}"}, 500
        
        # 3. Send the .docx file back
        return send_from_directory(app.config['OUTPUT_FOLDER'], 
                                   doc_output_name, 
                                   as_attachment=True)
    else:
        return {"error": "Only .zip files are allowed"}, 400

# This part is removed because the server (Gunicorn) will run the app
# if __name__ == "__main__":
#     app.run(host='0.0.0.0', port=5000, debug=True)