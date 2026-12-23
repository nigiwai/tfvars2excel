# tfvars2excel

## 説明

tfvarsファイルとExcelファイルの相互変換を行います。また、Excelファイルからmap形式のtfvarsファイルを生成します。

## 前提条件

- Python 3.11以上
- pip (Pythonパッケージインストーラー)

## 準備

1. 仮想環境を作成してアクティブにします:

    ```sh
    python -m venv venv
    .\venv\Scripts\activate
    ```

2. 必要なパッケージをインストールします:

    ```sh
    pip install -r requirements.txt
    ```

3. 必要に応じて`.env`ファイルを作成し、処理対象から除外するシート名の文字列を指定します:

    ```env
    1_SHEET_NAME_PREFIXES='ヒアリングシート'
    2_BAN_WORDS=azurerm,General
    3_SHEET_NAME_BLACKLIST=_,README
    ```

`3_excel2map.py`は、非表示シートと`3_SHEET_NAME_BLACKLIST`に指定した文字列を含むシートを除外し、それ以外のシートを処理します。複数の文字列はカンマで区切って指定します。未設定または空の場合は、表示されているすべてのシートを処理します。
出力ファイルが既に存在する場合は追記します。除外されたシートの以前の出力も残るため、不要な場合は出力ファイルを確認してください。

## 使用方法

### Excelファイルからtfvarsファイルを生成

```cmd
python 1_excel2tfvars.py <excel_filepath>
```

### tfvarsファイルからExcelファイルを生成

```cmd
python 2_tfvars2excel.py <tfvars_filepath> <excel_filepath>
```

### Excel(2次元表)からmap出力

```cmd
python 3_excel2map.py <excel_filepath>
```

## ライセンス

MITライセンス
