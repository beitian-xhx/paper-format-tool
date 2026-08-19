"""统一入口 —— 打包成单文件 exe。

用法：
  paper-format.exe                  → 启动本地 Web UI（默认，自动开浏览器）
  paper-format.exe --web --port 9000 --no-browser  → Web UI（自定义端口/不开浏览器）
  paper-format.exe 草稿.docx --template 模板.docx ...  → CLI 排版
  paper-format.exe -h / --help      → CLI 帮助

路由规则：无参数 或 第一个参数是 --web/--web-ui → Web UI；
          其余任何参数（含 -h/--help/草稿路径）→ CLI。
"""
import sys


def main() -> int:
    args = sys.argv[1:]
    if not args or args[0] in ("--web", "--web-ui"):
        # Web UI 模式：解析 --port / --no-browser
        port = 8765
        open_browser = True
        if args:
            try:
                i = args.index("--port")
                port = int(args[i + 1])
            except (ValueError, IndexError):
                print("[提示] --port 需跟数字端口，已用默认 8765")
            open_browser = "--no-browser" not in args
        from webui.server import serve
        serve(port=port, open_browser=open_browser)
        return 0

    # 其余参数（含 -h/--help 或草稿路径）→ CLI
    from src.main import main as cli_main
    return cli_main()


if __name__ == "__main__":
    sys.exit(main())
