from aspose.email_foss.msg import MapiMessage, RECIPIENT_TYPE_TO

# Create message with subject and body
msg = MapiMessage.create("Monthly Report", "Please find the report attached.")

# Add recipient
msg.add_recipient("alice@example.com", display_name="Alice Smith")

# Add file attachment
with open("LCM_Tracker.xlsx", "rb") as f:
    msg.add_attachment("LCM_Tracker.xlsx", f.read(), mime_type="application/vnd.ms-excel")

# Save as .msg
msg.save("output.msg")
