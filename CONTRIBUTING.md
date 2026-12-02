# Contributing

感谢参与改进这个工具。

## 开发环境

- Windows 10/11
- Python 3.10+
- `pip install -r requirements-dev.txt`
- 运行：`python src\发票信息提取工具.py`
- 测试：`pytest -q`

## 提交前检查

1. 不要提交任何真实发票 PDF、发票号码、购买方/销售方、金额、地址、个人配置或密钥。
2. 新规则/示例请使用通用商品名，不要使用真实购买记录。
3. 不要提交 `%APPDATA%`、`dist/`、`build/`、`dist_install/` 或本地生成的 Word/Excel/PDF。
4. 修改分类逻辑时，补一个不依赖真实 PDF 的单元测试。
5. 确认 `.gitignore` 没有把内置模板/示例规则表一起忽略。

## Pull Request

- 一个 PR 尽量只做一件事，说明动机、改动和验证方式。
- 不要 reformat 无关文件。
- 如果改动用户可见行为，请同步更新 `README.md` 或 `docs/使用说明.md`。

## 安全问题

请阅读 [SECURITY.md](SECURITY.md)，不要公开披露个人数据或安全细节。
