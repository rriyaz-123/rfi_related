


import base64
import json
import os
import sys

def get_resource_path(relative_path):
    """Get the absolute path to a resource, whether running .py or .exe."""
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), relative_path)

def load_auth_header():
    def load_config(path="config_rfi.json"):
        full_path = get_resource_path(path)
        with open(full_path, 'r') as f:
            return json.load(f)

    config = load_config()

    credentials = f"{config['username']}:{config['password']}"
    encoded = base64.b64encode(credentials.encode()).decode()
    return f"Basic {encoded}"

auth_header = load_auth_header()
