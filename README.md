PyCharm (Python script)
        ↓  POST request with query
   n8n Webhook Trigger
        ↓
   Read Excel File (n8n Excel node)
        ↓
   Azure OpenAI Agent (analyze + generate chart spec)
        ↓
   Code Node (render chart as HTML/image)
        ↓
   Webhook Response → back to PyCharm
        ↓
   PyCharm displays result (browser / matplotlib)