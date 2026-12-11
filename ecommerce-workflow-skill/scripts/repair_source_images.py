"""独立补齐商品源图片，也支持卖家精灵以US/UK等站点命名的导出表。"""
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'modules'))
from shared.source_images import main


if __name__ == '__main__':
    raise SystemExit(main())
