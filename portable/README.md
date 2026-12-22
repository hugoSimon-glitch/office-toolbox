# 內附 Python 3.11.9（64-bit Windows）

`start.bat` 揀 5 就會用：自動解壓去 `portable/python311/`，再由 `wheels/` 離線安裝套件。壞咗就刪除 `portable/python311/` 再揀 5。

- `python-3.11.9-embed-amd64.zip`：來自 https://www.python.org/ftp/python/3.11.9/ ，未經修改
- `wheels/`：來自 https://pypi.org ，對應 `requirements.txt`。改咗 `requirements.txt` 就要更新：

```powershell
.\.venv\Scripts\python.exe -m pip download --only-binary=:all: --platform win_amd64 --python-version 3.11 --implementation cp -d portable\wheels -r requirements.txt pip
```

各套件嘅授權條款喺安裝後嘅 `*.dist-info` 資料夾。

自己解壓都得：解壓去 `portable/python311/` 再揀 5，或者解壓去其他資料夾，再揀 4 輸入 `python.exe` 路徑。

## SHA-256

```text
009d6bf7e3b2ddca3d784fa09f90fe54336d5b60f0e0f305c37f400bf83cfd3b *python-3.11.9-embed-amd64.zip
d6f88de62e1d4e38ecb1077eb9724cd0eff29d2a08ca16a401e9b9e93f117cf9 *wheels/beautifulsoup4-4.15.0-py3-none-any.whl
ba0efaa9080b619ff2f3459d1d500c57bddea4a6b424b60a91141db6fd2f08bc *wheels/blinker-1.9.0-py3-none-any.whl
7422df25243767b9877031a2248cb14d09ddac9beee846f4cef3d5c9191d488f *wheels/certifi-2026.11.20-py3-none-any.whl
42f6930c31dc7f50732c9ae793c2786c7b6b044195967bbdde40bb9be81c4cc0 *wheels/cffi-2.1.1-cp311-cp311-win_amd64.whl
cd5422fd4f8a7859846c9289e310dd95c0d1890c31819667942753e510f88f69 *wheels/charset_normalizer-3.5.3-cp311-cp311-win_amd64.whl
8bb5376d2006950386f8c6427613334a2acadc5f559cb80e638d00b4df957e37 *wheels/click-8.5.1-py3-none-any.whl
4cff43c6fde29acf0466adca952a9be5832e08fc4486d2e2bc500578b15c4854 *wheels/cryptography-51.0.1-cp311-abi3-win_amd64.whl
7a91720bc756843502c3b7504c77b8fe44217c85c537d85037f0f536151b2caa *wheels/et_xmlfile-2.0.0-py3-none-any.whl
f4bcbefc124291925f1a26446da31a5178f9483862233b23c0c96a20701f670c *wheels/flask-3.1.3-py3-none-any.whl
31a31af1332d71003834bba75d6ace36b5c68932a27e803d745d3fb0e78988e4 *wheels/idna-3.22-py3-none-any.whl
c6242fc49e35958c8b15141343aa660db5fc54d4f13a1db01a3f5891b98700ef *wheels/itsdangerous-2.2.0-py3-none-any.whl
85ece4451f492d0c13c5dd7c13a64681a86afae63a5f347908daf103ce6d2f67 *wheels/jinja2-3.1.6-py3-none-any.whl
6e602ff0a6e619f8e39f9aee9f8b4b8dd88d28e3c650dafe62299f30b69b10f0 *wheels/lxml-6.2.1-cp311-cp311-win_amd64.whl
fdb4ca07ab75ffadab4a8b135ad59cdbb3156b99310f3d565370da74a15d6bd3 *wheels/markupsafe-3.0.4-cp311-cp311-win_amd64.whl
1e254a00cdf42b1e4d5b3d68d33af63268d41340d8885df2ab6470f2e1500147 *wheels/numpy-2.4.6-cp311-cp311-win_amd64.whl
5282c12b107bffeef825f4617dc029afaf41d0ea60823bbb665ef3079dc79de2 *wheels/openpyxl-3.1.5-py2.py3-none-any.whl
8d05bf79cd3527d60b2d43f64f3463ed959697e5eada0e26dcfb742d49058441 *wheels/pandas-3.1.2-cp311-cp311-win_amd64.whl
366585ba97e80dffa8f00cebe303d2f381884d8637af4ce422f1df3ef38111a9 *wheels/pdfminer_six-20260107-py3-none-any.whl
81fd7c493ac69a0645a68da49320e4e2cace05d99824439accc7b5b3d955f3bc *wheels/pdfplumber-0.11.11-py3-none-any.whl
d7710eb676e9bb68965cb045be0d333b4c0d7f9dfbaa7fbf121385b1588683d3 *wheels/pillow-13.0.0-cp311-cp311-win_amd64.whl
5a08f47025d7d2502ca1434017098ba9ad26ab253cbfde8065aa4accc0d22afb *wheels/pip-26.3.1-py3-none-any.whl
a076f3f489b39b43ed13563a1dafe42447445bec2e294154ec5c57fcdda4c85e *wheels/pycparser-3.12-py3-none-any.whl
50c057d2928b337757944aff50d9da4f72666381f9f94f3684f490f1380bd3f7 *wheels/pypdf-7.4.2-py3-none-any.whl
20b6c37a2e88c2f8a446f4c64fa782fb55851202026bff743583be7ea7be47dc *wheels/pypdfium2-5.16.0-py3-none-win_amd64.whl
a5e246f79eb80475e691bf93862cead98decd8a498cf53ba0516fcdc0f50dc1c *wheels/python_dateutil-4.0.0-py3-none-any.whl
3fd478f3250fbbbfd3b94fe1e985955737c145627498896a8a6bf81f4baf66c7 *wheels/python_docx-1.2.0-py3-none-any.whl
2a0d60c172f83ac6ab31e4554906c0f3b3588d37b5cb939b1c061f4907e278e0 *wheels/requests-2.34.2-py3-none-any.whl
8596eb8967d744174820280fa62b4542a2e955bfaccca73ed8a13c6eb8e9b502 *wheels/soupsieve-2.10-py3-none-any.whl
481caa481374e813c1b176ada14e97f1f67a4539ce9cfeb3f350d78d6370c2e8 *wheels/typing_extensions-4.16.0-py3-none-any.whl
0a10eec6e13ef16b627fabed9a5f2ba61a62b1c67f327305f4e7e412a70b4aec *wheels/tzdata-2026.6-py2.py3-none-any.whl
12e17a1ecf5a4b92c85b50e43c624b039033bf0ffadb98f77cd8e53fa57b0435 *wheels/urllib3-2.8.1-py3-none-any.whl
6392e50c78460ba618e5b21f08a71f59c99ce99cdc6cf6e3dd7e6ccca8754fab *wheels/werkzeug-3.1.9-py3-none-any.whl
```
