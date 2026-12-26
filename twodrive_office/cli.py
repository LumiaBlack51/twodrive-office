import argparse
import math
import sys
from dataclasses import replace
from pathlib import Path

from .policy import Settings, SaveError, config_path, normalized


def main():
    parser = argparse.ArgumentParser(description="TwoDrive Office AutoSave 本地设置和服务")
    parser.add_argument("--config", type=Path, default=config_path())
    sub = parser.add_subparsers(dest="command", required=True)
    configure = sub.add_parser("configure", help="保存挂载目录和默认副本目录")
    configure.add_argument("--mount-root")
    configure.add_argument("--copy-directory")
    configure.add_argument("--sync-interval", type=float, help="发布到 TwoDrive 的间隔秒数（默认 180）")
    sub.add_parser("status", help="检查设置和挂载（不显示凭据）")
    sub.add_parser("pending", help="列出保留的本地待同步版本（不修改或提交）")
    sub.add_parser("recover", help="所有办公软件退出后，安全重试保留的本地版本")
    serve = sub.add_parser("serve", help="按需启动本地桥接服务")
    serve.add_argument("--idle-timeout", type=float, default=30,
                       help="无进行中的请求及认证请求/心跳后退出的秒数（正有限数，默认 30）")
    args = parser.parse_args()
    try:
        settings = Settings.load(args.config)
        if args.command == "pending":
            import json
            from .local_save import read_manifest, state_directory
            failed = False
            for manifest in state_directory().glob("*/pending.json"):
                try:
                    data = read_manifest(manifest)
                except (ValueError, OSError, RecursionError) as exc:
                    failed = True
                    print(f"无法读取暂存清单，已保留目录 {manifest.parent}（{exc}）", file=sys.stderr)
                    continue
                print(json.dumps({"target": data["target"], "local_path": str(manifest.parent / data["blob"])},
                                 ensure_ascii=False))
            if failed:
                parser.exit(1)
            return
        if args.command == "recover":
            from .lifecycle import OfficePresence, ALL_EDITORS
            from .local_save import LocalSaveQueue
            if OfficePresence(names=ALL_EDITORS).running():
                raise SaveError("请先正常关闭办公软件，再恢复本地待同步版本")
            queue = LocalSaveQueue(settings)
            try:
                queue.allow_recovery()
                revisions = list(queue.records)
                queue.tick()
                committed = sum(record.blob is None for record in revisions)
                skipped, other = queue.recovery_counts()
                print(f"挂载目录恢复结果：已提交 {committed}，异根跳过 {skipped}，其他未完成 {other}。"
                      "云端完成状态由 TwoDrive 管理", flush=True)
                if skipped or other:
                    raise SaveError("仍有未提交版本；请用 pending 查看，检查原挂载目录或目标冲突")
            finally:
                queue.shutdown()
            return
        if args.command == "configure":
            if args.mount_root:
                root = normalized(args.mount_root)
                settings = replace(settings, mount_root=root, copy_directory=root / "Office AutoSave")
            if args.copy_directory:
                settings = replace(settings, copy_directory=normalized(args.copy_directory))
            if args.sync_interval is not None:
                settings = replace(settings, sync_interval_seconds=args.sync_interval)
            settings = settings.save(args.config)
            print("设置已保存：", args.config)
        elif args.command == "serve":
            from .bridge import Bridge, make_server
            from .lifecycle import activation_socket, serve_on_demand
            if not math.isfinite(args.idle_timeout) or args.idle_timeout <= 0:
                raise SaveError("退出延迟必须是大于零的有限秒数")
            bridge = Bridge(settings)
            server = make_server(bridge, listener=activation_socket(settings.bridge_port))
            print(f"TwoDrive Office 本地服务：http://127.0.0.1:{settings.bridge_port}", flush=True)
            try:
                serve_on_demand(server, args.idle_timeout)
            except KeyboardInterrupt:
                pass
            finally:
                server.server_close()
                bridge.local_saves.shutdown()
            return
        settings.check_mount()
        print("TwoDrive 挂载可用：", settings.mount_root)
        print("默认副本目录：", settings.copy_directory)
    except (SaveError, ValueError, OSError) as exc:
        parser.exit(1, str(exc) + "\n")


if __name__ == "__main__":
    main()
