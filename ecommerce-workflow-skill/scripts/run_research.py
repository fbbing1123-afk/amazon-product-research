"""当前统一调度入口；原有各模块命令仍可独立运行。"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'modules'))
from shared.research_workflow import main


if __name__ == '__main__':
    raise SystemExit(main())
