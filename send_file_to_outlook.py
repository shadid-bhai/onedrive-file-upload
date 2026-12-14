import os
import msal
import requests

#ids and file locations
CLIENT_ID = '2d5991fd-9269-475f-904f-79fcf5851eb1'
SCOPES = ['Files.ReadWrite']
LOCAL_FILE_PATH = "D:\\PDFs\\Study Materials\\Hands on Machine Learning.epub"
ONEDRIVE_FOLDER = 'PDFs/Study Materials'

#file size variables
CHUNK_SIZE = 320 * 1024 * 10
SMALL_FILE_LIMIT = 4 * 1024 * 1024

#take permission
app = msal.PublicClientApplication(CLIENT_ID, authority='https://login.microsoftonline.com/15776a96-aba7-417e-b8c0-61ccbbe12606')
result = app.acquire_token_interactive(scopes=SCOPES)

#see if permission was granted
if 'access_token' not in result:
	raise Exception(f"Authentication failed: {result.get('error_description')}")

access_token = result['access_token']

#cleaning up the filename for further operation
file_name = os.path.basename(LOCAL_FILE_PATH)
file_size = os.path.getsize(LOCAL_FILE_PATH)
clean_folder = ONEDRIVE_FOLDER.strip('/')
headers = {
    "Authorization": f"Bearer {access_token}",
    "Content-Type": "application/octet-stream",
}

#auth header
auth_headers = {
	"Authorization": f"Bearer {access_token}"
}


#url to upload the file to
if clean_folder:
	upload_url = (f"https://graph.microsoft.com/v1.0/me/drive/root:/{clean_folder}/{file_name}")
else:
	upload_url = (f"https://graph.microsoft.com/v1.0/me/drive/root:/{file_name}")

#check if the file already exists, if not then upload
check_response = requests.get(upload_url, headers=auth_headers)


#checks file existence in cloud
if check_response.status_code == 200:
	print('File already there')
elif check_response.status_code != 404:
	print(f"Error checking file ({check_response.status_code}):", check_response.text)
else:
	#file not in cloud, so put file in
	if file_size <= SMALL_FILE_LIMIT:	#sees if file exceeds 4MB

		#simple put reqeust for small file
		with open(LOCAL_FILE_PATH, 'rb') as upload:
			response = requests.put(f"{upload_url}:/content", headers=headers, data=upload)

	else:
		#creating a session since big file
		session_url = f"{upload_url}:/createUploadSession" #the url for the upload sesh
		session_body = {
		"item":{
				"@microsoft.graph.conflictBehavior": "fail",
				"name": file_name
			}
		}

		session_response = requests.post(session_url, headers=auth_headers, json=session_body)
		if session_response.status_code not in (200,201):
			raise Exception(f"Failed to create upload session ({session_response.status_code}): {session_response.text}")

		upload_url = session_response.json()['uploadUrl']

		with open(LOCAL_FILE_PATH, 'rb') as f:
			start = 0
			while start < file_size:
				chunk = f.read(CHUNK_SIZE)
				end = start + len(chunk) - 1
				chunk_headers = {
                    "Content-Length": str(len(chunk)),
                    "Content-Range": f"bytes {start}-{end}/{file_size}",
                }
				response = requests.put(upload_url, headers=chunk_headers, data=chunk)

				if response.status_code in (200,201):
					break
				elif response.status_code == 202:
					percent = ((end+1)/file_size) * 100
					print(f"File uploaded: {percent:.1f}%")
					start = end + 1
				else:
					raise Exception(f"Chunk upload failed ({response.status_code}): {response.text}")


	if response.status_code in (200,201):
		item = response.json()
		print('upload successful!')
		print(f"file url: {item.get('webUrl')}")
	else:
		print(f"failed to upload ({response.status_code}):", response.txt)