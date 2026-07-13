import requests

# Define the CloudConvert API URL and your API key
url = "https://api.cloudconvert.com/v2/convert"
api_key = "eyJ0eXAiOiJKV1QiLCJhbGciOiJSUzI1NiJ9.eyJhdWQiOiIxIiwianRpIjoiYmQ4MWM4ZjhmY2E2ZTU2MjdiYTE5YzNmMzQ0ZDg5N2YzYWRkMTI5ZjA5NDJiZmJjZGIwNzRjZTU3NTM4MjYyZmM3NGQ4OGVmNjZmNmEzODMiLCJpYXQiOjE3MjUyNTczNzQuNDgxNDI5LCJuYmYiOjE3MjUyNTczNzQuNDgxNDMxLCJleHAiOjQ4ODA5MzA5NzQuNDc3NDM5LCJzdWIiOiI2OTQ2Mjk2OCIsInNjb3BlcyI6WyJ1c2VyLnJlYWQiLCJ1c2VyLndyaXRlIiwidGFzay5yZWFkIiwidGFzay53cml0ZSIsIndlYmhvb2sud3JpdGUiLCJwcmVzZXQucmVhZCIsInByZXNldC53cml0ZSJdfQ.KAUq267YmpBlxbwkBsJqR5MGIVb5zD1RqbfZEppplTbLNdTfN2GznY4lfv6RirR9SQvRjhEZXfQqsGwI7H_6zgUTyHq5TOMb_LrzVGC0VjNilb_vkH9QjgIJW5A1SIdVvkXBvwLbTfUpULuRJpPmri-SFJjmJF0yxNaYR6ghQALvVqkNy20q9Q5AVU0WLh3aXpgmtRQ8JtEzaqUfzSGLdDwMfdmen29YjkSR29mUIe1VtjuUSwek4c6MUvWEcDhkxsx24irT3Y1FOocIt79BknKLoGeMXMuKI2y1IkBb2hQTrGu5Q7bUNtUaIDi4Ib3I2rJek-Bj2DIReW8VwEFI-NgJUtQNh6rslaIsmDCukz1cN71juO9oDPDEAeQ3kk-x5wfxT6jKCbY1cewVIdh3Bf_jVguNVjUsbp0W0O_1GVag2PjD1xMbRU-CWAS5vOX7o_nV52-fzhqSVtB2XXmWgS6jc7sfFOpv2QZqhEtWNF2ITCyKH0NQMLU1gz0j3WrY3NAuraU25HrJlW6lWF45MKZDuEXLktXYvRkOcEFM-ADaBpbzu_Ggstm0b8beztQ25kJZ13KAaSPt6FZpfEjnUcx4lRV2pWqgLdo1eW"
upload_url = 'https://api.cloudconvert.com/v2/import/upload'

file = r'C:\Users\ngyyang\Desktop\ExcelCombination\Batch2.csv'
# Upload the file
files = {'file': open(file, 'rb')}
response = requests.post(upload_url, headers={'Authorization': f'Bearer {api_key}'}, files=files)

# Check response
if response.status_code == 200:
    file_id = response.json()['data']['id']
    print(f'File uploaded successfully, file_id: {file_id}')
else:
    print('Error uploading file:', response.status_code, response.text)


convert_url = 'https://api.cloudconvert.com/v2/jobs'
data = {
    "tasks": {
        "import-1": {
            "operation": "import/url",
            "url": f"https://api.cloudconvert.com/v2/import/upload/{file_id}"  # Use the uploaded file URL
        },
        "convert-1": {
            "operation": "convert",
            "input": "import-1",
            "input_format": "csv",
            "output_format": "xls"
        },
        "export-1": {
            "operation": "export/url",
            "input": "convert-1"
        }
    }
}

response = requests.post(convert_url, json=data, headers={'Authorization': f'Bearer {api_key}'})

if response.status_code == 201:
    job_id = response.json()['data']['id']
    print(f'Conversion job created, job_id: {job_id}')
else:
    print('Error creating conversion job:', response.status_code, response.text)

job_status_url = f'https://api.cloudconvert.com/v2/jobs/{job_id}'

response = requests.get(job_status_url, headers={'Authorization': f'Bearer {api_key}'})

if response.status_code == 200:
    job_data = response.json()['data']
    if job_data['status'] == 'finished':
        download_url = job_data['tasks'][2]['result']['files'][0]['url']
        print(f'Download your file from: {download_url}')
    else:
        print('Job not finished yet')
else:
    print('Error checking job status:', response.status_code, response.text)