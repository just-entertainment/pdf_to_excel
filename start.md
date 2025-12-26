改显存变量
conda env config vars set MINERU_VIRTUAL_VRAM_SIZE=8



启动docker中N8N-file  active启动

启动mineru服务
mineru-api --host 0.0.0.0 --port 8000
启动转换服务
cd html_to_excel
python N8N.py