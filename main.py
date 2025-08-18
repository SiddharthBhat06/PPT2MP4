import os
import shutil
import time
import requests
import win32com.client
import pythoncom
from msal import PublicClientApplication
import streamlit as st

# --- Config ---
CLIENT_ID = os.getenv("AZURE_CLIENT_ID")  # Do not hardcode; keep secret
TENANT_ID = os.getenv("AZURE_TENANT_ID")  # Do not hardcode; keep secret
SCOPES = ["https://graph.microsoft.com/Files.Read.All"]
AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"

if not CLIENT_ID or not TENANT_ID:
    st.error("AZURE_CLIENT_ID and AZURE_TENANT_ID must be set in environment variables.")
    st.stop()

app = PublicClientApplication(CLIENT_ID, authority=AUTHORITY)

base_downloads = os.path.join(os.path.expanduser("~"), "Downloads")
to_run_folder = os.path.join(base_downloads, "Input_folder")
processed_folder = os.path.join(to_run_folder, "Archives")
os.makedirs(processed_folder, exist_ok=True)

# --- Folder mapping (replace with your own) ---
folder_map = {
    "ParentFolderExample1": {
        "SharedFolderA": r"C:\Path\To\Your\Output\Folder1"
    },
    "ParentFolderExample2": {
        "SharedFolderB": r"C:\Path\To\Your\Output\Folder2"
    }
    # Add your mappings here; do not include real user/company names or sensitive folder structures
}

# --- Authentication manager ---
@st.cache_resource
class AuthManager:
    def __init__(self):
        self.flow = None
        self.token = None

    def initiate_device_flow(self):
        self.flow = app.initiate_device_flow(scopes=SCOPES)
        if "user_code" not in self.flow:
            raise Exception(f"Device flow initiation failed: {self.flow}")
        return self.flow["message"]

    def acquire_token(self):
        if not self.flow:
            raise Exception("Device flow not initiated.")
        result = app.acquire_token_by_device_flow(self.flow)
        if "access_token" not in result:
            raise Exception("Authentication failed.")
        self.token = result["access_token"]
        return self.token

# --- File operations ---
def list_and_download_files(token, fold_name, local_dir):
    headers = {"Authorization": f"Bearer {token}"}
    os.makedirs(local_dir, exist_ok=True)
    shared_url = "https://graph.microsoft.com/v1.0/me/drive/sharedWithMe"
    response = requests.get(shared_url, headers=headers)
    response.raise_for_status()
    vsb_folder = None
    for item in response.json().get("value", []):
        if item["name"] == fold_name and "folder" in item:
            vsb_folder = item["remoteItem"]
            break
    if not vsb_folder:
        raise Exception(f"{fold_name} folder not found in shared items")
    drive_id = vsb_folder["parentReference"]["driveId"]
    item_id = vsb_folder["id"]
    children_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/children"
    response = requests.get(children_url, headers=headers)
    response.raise_for_status()
    files = []
    for item in response.json().get("value", []):
        if "file" in item:
            download_url = item["@microsoft.graph.downloadUrl"]
            local_path = os.path.join(local_dir, item["name"])
            with requests.get(download_url, stream=True) as r:
                with open(local_path, "wb") as f:
                    for chunk in r.iter_content(chunk_size=8192):
                        f.write(chunk)
            files.append(local_path)
    return files

def ppt_to_mp4(ppt_path, output_mp4_path=None, slide_duration=10, height=720, fps=30, quality=1):
    pythoncom.CoInitialize()
    try:
        if not os.path.exists(ppt_path):
            raise FileNotFoundError(f"[❌] File not found: {ppt_path}")
        if not ppt_path.lower().endswith((".pptx", ".pptm")):
            raise ValueError("[❌] File must be a .pptx or .pptm PowerPoint file")
        if output_mp4_path is None:
            output_mp4_path = os.path.splitext(ppt_path)[0] + ".mp4"
        ppt = win32com.client.Dispatch("PowerPoint.Application")
        ppt.Visible = True
        presentation = ppt.Presentations.Open(ppt_path)
        presentation.CreateVideo(output_mp4_path, -1, slide_duration, height, fps, quality)
        while True:
            status = presentation.CreateVideoStatus
            if status == 3:  # SUCCESS
                break
            elif status == 0:  # FAILED
                raise Exception("Export failed.")
            time.sleep(2)
        presentation.Close()
        ppt.Quit()
    finally:
        pythoncom.CoUninitialize()

# --- Main UI ---
def main():
    st.title("PowerPoint to MP4 Converter with Microsoft Graph Authentication")

    auth_manager = AuthManager()

    if "authenticated" not in st.session_state:
        st.session_state.authenticated = False
    if "token" not in st.session_state:
        st.session_state.token = None

    # --- Authentication ---
    if not st.session_state.authenticated:
        st.write("### Step 1: Authenticate")
        if st.button("Start Authentication"):
            try:
                message = auth_manager.initiate_device_flow()
                st.session_state.device_flow_message = message
                st.session_state.flow = auth_manager.flow
                # NEW: Store verification_uri and user_code
                st.session_state.verification_uri = auth_manager.flow.get("verification_uri")
                st.session_state.user_code = auth_manager.flow.get("user_code")
            except Exception as e:
                st.error(f"Authentication initiation failed: {e}")

        # Show the Microsoft sign-in message and button
        if "device_flow_message" in st.session_state:
            if st.session_state.get("verification_uri"):
                st.write("Copy the code below and paste it in the auth window :")
                st.code(st.session_state.user_code, language="text")
                st.link_button("Open Microsoft Auth Window", st.session_state.verification_uri)
            if st.button("Complete Authentication"):
                try:
                    token = auth_manager.acquire_token()
                    st.session_state.token = token
                    st.session_state.authenticated = True
                    st.success("Authentication successful!")
                except Exception as e:
                    st.error(f"Authentication failed: {e}")

    # --- Folder and parameter selection ---
    if st.session_state.authenticated:
        st.write("### Step 2: Enter Parameters")

        # --- Three chained dropdowns ---
        parent_folders = list(folder_map.keys())
        parent = st.selectbox("Parent Folder", parent_folders)
        if parent:
            shared_folders = list(folder_map[parent].keys())
            shared = st.selectbox("Shared Folder Name", shared_folders)
            if shared:
                output_path = folder_map[parent][shared]
                st.info(f"Selected output path: `{output_path}`")
        else:
            st.warning("Please select a parent folder.")
            return

        # --- Conversion presets ---
        st.write("#### PowerPoint to MP4 Conversion Presets")
        if "preset" not in st.session_state:
            st.session_state.preset = None

        col1, col2 = st.columns(2)
        with col1:
            if st.button("Full HD Conversion (1080p, Maximum Quality)"):
                st.session_state.preset = 'full_hd'
                st.success("Set preset: Full HD (1080p, Quality 100)")
        with col2:
            if st.button("Audio Conversion (720p, Minimum Quality)"):
                st.session_state.preset = 'audio'
                st.success("Set preset: Audio/Video (720p, Quality 1)")

        if st.session_state.preset is None:
            st.warning("Please select a conversion preset")
            return

        st.write("#### PowerPoint to MP4 Conversion Parameters")
        slide_duration = st.number_input("Slide Duration (seconds)", min_value=1, max_value=60, value=10)
        fps = st.number_input("Frames Per Second", min_value=1, max_value=60, value=30, step=1)

        # --- Run conversion ---
        if st.button("Run Download and Conversion"):
            if st.session_state.preset == 'full_hd':
                height = 1080
                quality = 100
            else:  # 'audio'
                height = 720
                quality = 1

            try:
                with st.spinner("Downloading files..."):
                    files = list_and_download_files(st.session_state.token, shared, to_run_folder)
                st.success(f"Downloaded {len(files)} files.")

                os.makedirs(output_path, exist_ok=True)

                processed_files = []
                for ppt_file in files:
                    name = os.path.splitext(os.path.basename(ppt_file))[0]
                    output_mp4 = os.path.join(output_path, f"{name}.mp4")
                    with st.spinner(f"Converting {name} to MP4..."):
                        ppt_to_mp4(
                            ppt_file, output_mp4,
                            slide_duration=slide_duration,
                            height=height,
                            fps=fps,
                            quality=quality
                        )
                    processed_files.append(output_mp4)
                    shutil.move(ppt_file, os.path.join(processed_folder, os.path.basename(ppt_file)))
                st.success(f"Converted {len(processed_files)} files to MP4.")

                st.write("### Download MP4 files")
                for mp4_file in processed_files:
                    with open(mp4_file, "rb") as f:
                        st.download_button(
                            label=f"Download {os.path.basename(mp4_file)}",
                            data=f,
                            file_name=os.path.basename(mp4_file)
                        )

            except Exception as e:
                st.error(f"Error: {e}")

if __name__ == "__main__":
    main()
