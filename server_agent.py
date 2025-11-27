from flask import Flask, request, jsonify,make_response
import pythoncom
import win32com.client as win32
import os

app = Flask(__name__)

@app.route('/open_outlook_draft', methods=['POST'])
def open_draft():
    attachment_path = None
    try:
        pythoncom.CoInitialize()
        outlook = win32.Dispatch('Outlook.Application')

        recipients = request.form.get('recipients')
        if recipients:
            import json
            recipients = json.loads(recipients)
        else:
            recipients = []

        subject = request.form.get('subject', 'טיוטת קו"ח חדשה')
        body_html = request.form.get('body_html', '')

        # קובץ מצורף
        attachment_file = request.files.get('attachment')
        if attachment_file:
            attachment_path = os.path.join(os.getcwd(), attachment_file.filename)
            attachment_file.save(attachment_path)

        if not recipients:
            response = make_response(jsonify({"status": "success", "message": f"נפתחו {opened_drafts} טיוטות ב-Outlook."}))
            response.headers['Content-Type'] = 'application/json'
            return response


        opened_drafts = 0
        for recipient in recipients:
            if not recipient: continue
            mail = outlook.CreateItem(0)
            mail.To = recipient
            mail.Subject = subject
            mail.HTMLBody = body_html
            if attachment_path and os.path.exists(attachment_path):
                mail.Attachments.Add(attachment_path)
            mail.Display()
            opened_drafts += 1

        return jsonify({"status": "success", "message": f"נפתחו {opened_drafts} טיוטות ב-Outlook."})

    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500
    finally:
        pythoncom.CoUninitialize()
        if attachment_path and os.path.exists(attachment_path):
            os.remove(attachment_path)

if __name__ == '__main__':
    app.run(port=5000, debug=True)
