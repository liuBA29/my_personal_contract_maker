# Запуск API для n8n из корня проекта
# Команда: python run_api.py

import os
import sys

# Переход в папку проекта (где лежит api.py и src/)
project_dir = os.path.dirname(os.path.abspath(__file__))
os.chdir(project_dir)
sys.path.insert(0, project_dir)

if __name__ == "__main__":
    import uvicorn
    uvicorn.run("api:app", host="0.0.0.0", port=8000)
