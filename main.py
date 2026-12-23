"""FreeToGame 海外免费游戏数据采集与分析工具（命令行入口）。

常用命令（在 freetogame/ 目录下运行）：
  python main.py update                 # 定期更新推荐：全量刷新详情 -> 清洗 -> 分析 -> 导出 Excel/报告
  python main.py all                    # 增量：拉目录，仅重抓新增/变化/失败项 -> 清洗 -> 分析 -> 导出
  python main.py all --full-refresh     # 同 update：忽略缓存重抓所有详情
  python main.py collect                # 仅采集（断点续传、增量、自动重试失败项）
  python main.py collect --full-refresh # 仅全量重抓详情
  python main.py process                # 仅重建清洗表 + raw_games.csv
  python main.py analyze                # 仅重建分析表 + 图表（使用已清洗数据）
  python main.py export                 # 仅重建 Excel / 异常 CSV / HTML 报告（使用已有分析）
  python main.py status                 # 查看最近一次采集摘要
"""
import json
import sys
import time

import config


def _status():
    if not config.STATE_PATH.exists():
        print("尚无采集状态，请先运行 python main.py collect")
        return
    state = json.loads(config.STATE_PATH.read_text(encoding="utf-8"))
    print("最近一次采集摘要：")
    for key in (
        "last_collect_at", "run_id", "list_count", "active_total", "with_detail", "fresh_detail",
        "detail_fetched_this_run", "detail_failed_this_run", "http_requests", "retries", "failed_ids",
    ):
        if key in state:
            print(f"  {key}: {state[key]}")
    if config.DB_PATH.exists():
        print(f"  数据库: {config.DB_PATH}")
    if config.XLSX_PATH.exists():
        print(f"  Excel: {config.XLSX_PATH}")


def main():
    command = sys.argv[1] if len(sys.argv) > 1 else "all"
    full_refresh = "--full-refresh" in sys.argv
    t0 = time.time()

    if command == "status":
        _status()
        return
    if command not in {"collect", "process", "analyze", "export", "all", "update"}:
        print(__doc__)
        sys.exit(1)

    # 延迟导入，保证 status / 帮助无需加载绘图库。
    import collector

    if command == "collect":
        collector.collect(full_refresh=full_refresh)
    elif command == "process":
        import processor
        processor.clean_all()
    elif command == "analyze":
        import analyzer
        analyzer.analyze()
    elif command == "export":
        import exporter
        exporter.export_all()
    elif command in {"all", "update"}:
        import analyzer
        import exporter
        import processor

        if command == "update":
            full_refresh = True
        collector.collect(full_refresh=full_refresh)
        processor.clean_all()
        analyzer.analyze()
        exporter.export_all()

    print(f"完成 [{command}]，用时 {time.time() - t0:.1f}s")


if __name__ == "__main__":
    main()
