# GGTabulator
Goods Groupon Tabulater——谷圈开团打表小助手  
[Github Release - 点击下载](
https://github.com/Banny-D/GGTabulator/releases/download/Latest/GGT_latest.zip)

## 简述

程序可将排表自动生成肾表，妈妈再也不用担心我打表出错啦  

- 谷圈拼团的**排表**，一般以商品名称作为第一列，调价和配比数（不保配的镭射票、拍立得等配比数不同）写在后面，接着是排表的cn列表，方便统计和更新余量。排表形如：

    |名称|调价|配比|cn|cn|
    |----|----|---|--|--|
    |角色1|+1|1|小a|
    |角色2|-0.5|2|小b|小c
    |...|...|...|...|

- 根据上述排表，在最后将制作**肾表**，方便对照收肾（收钱）。肾表形如：

    |cn|明细|肾款|
    |----|----|---
    |小a|角色1|6
    |小b|角色2|4.5
    |小c|角色2|4.5
    |...|...|...

众所周知谷圈的谷子种类有很多，且角色也很多，有时开团很难统计每位妈咪排了哪些、需要交多少钱，这个统计过程往往也很容易出错

本项目针对解决谷圈开团排表转肾表困难的问题，一键将排表转成肾表，方便团咪管理并节省打表的时间

## 本地使用

- **离线单文件版**　解压 `GGTabulator-offline.zip`，用新版浏览器打开 `GGTabulator.html`。排表模板已内置，无需安装 Python 或启动服务器。
- **网页版源码**　下载并解压完整仓库，双击 [docs/index.html](docs/index.html)，拖入排表即可预览、校验和导出。
- **命令行版**　安装下方 Python 依赖后，在仓库根目录运行 `python GGT.py`。已有打包版本的用户可将 `GGT.exe` 和 `input.xlsx` 放在同一目录运行。

两种方式使用相同的[排表模板](input.xlsx)。详见[操作步骤、填表规则与退补说明](docs/usage.md)。

## 环境配置

使用 Python 3.9，依赖仅包含 openpyxl 和 XlsxWriter。

```bash
python -m pip install -r requirements.txt
python GGT.py
```

## 测试

在仓库根目录运行。网页测试使用 Node.js 18 或更高版本，无需安装 npm 包。

```bash
python -m unittest -v
node --test tests/web.test.js
```

网页依赖及许可证位于 `docs/vendor/`，包括 ExcelJS 4.4.0、decimal.js-light 2.5.1 和 JSZip 3.10.1。

## 构建离线单文件版

先确认根目录的 `input.xlsx` 是可公开的示例模板。运行 `python build_release.py`，仅需 Python 标准库。构建脚本将网页、运行依赖、许可证、图标和模板合并到 `dist/GGTabulator.html`，同时生成可作为 Release 附件的 `dist/GGTabulator-offline.zip`。两者任选一个分发即可。

## 打包exe

Win: `pyinstaller -F GGT.py -i images/icon.ico`

MacOS: `pyinstaller -F -i images/icon.icns GGT.py`

## 开发者
邮箱：<xinyi.bit@qq.com>
