# 股债性价比 V3.0
1. 解压 ZIP。登录 https://github.com/ 创建仓库，将 app.py、engine.py、requirements.txt 上传到仓库根目录。
2. 登录 https://share.streamlit.io/ ，创建应用，选择该仓库、main 分支、app.py，点击 Deploy。
3. 部署成功后打开平台提供的网址。若出现错误，保存错误截图。
本地备选：安装 Python 3.12，执行 pip install -r requirements.txt，再执行 streamlit run app.py。
免费接口可能不可用；尚未联网验收。数据为历史日频，不是实时行情。2013年起以实际覆盖为准。参考线为此前10年滚动均值及样本标准差，至少252个有效样本。批量导入代码列须保留六位数字。回测不含股息和现金利息，不是投资建议。
