"""logging 配置 — bidgen_v6 全项目共享日志。

用法：
    from bid_core.logger import get_logger
    log = get_logger(__name__)
    log.info('生成开始')
    log.warning('评分项覆盖率不足', extra={'coverage': 0.65})

特性：
    - 自动按模块名分流
    - 控制台彩色输出（开发）+ 文件按日轮转（生产）
    - 可通过环境变量 BIDGEN_LOG_LEVEL 调整级别
"""
import logging
import logging.handlers
import os
import sys
import tempfile
from pathlib import Path

_CONFIGURED = False
_DEFAULT_LEVEL = logging.INFO
# 安全加固（2026-10-27）：级别名来自环境变量，是全仓唯一「外部决定反射名」的调用点。
# 改为白名单查表，不再对 logging 模块做属性反射。
_LEVEL_BY_NAME = {
    'CRITICAL': logging.CRITICAL,
    'FATAL': logging.CRITICAL,
    'ERROR': logging.ERROR,
    'WARNING': logging.WARNING,
    'WARN': logging.WARNING,
    'INFO': logging.INFO,
    'DEBUG': logging.DEBUG,
    'NOTSET': logging.NOTSET,
}


class IllegalLogLevelName(ValueError):
    """BIDGEN_LOG_LEVEL 取值不在白名单内。"""


def level_from_name(name: str) -> int:
    """把级别名解析为 logging 常量。

    白名单之外一律抛 IllegalLogLevelName（不做反射取值、不静默降级），
    调用方自行决定是回退还是中断。
    """
    key = (name or '').strip().upper()
    try:
        return _LEVEL_BY_NAME[key]
    except KeyError:
        raise IllegalLogLevelName(
            f'非法日志级别名 {name!r}：仅允许 {sorted(_LEVEL_BY_NAME)}'
        ) from None
# 默认写入系统临时目录（避免污染工作目录/发布目录）；
# 可用环境变量 BIDGEN_LOG_DIR 重定向到自定义目录。
_LOG_DIR = Path(os.environ.get('BIDGEN_LOG_DIR', str(Path(tempfile.gettempdir()) / 'bidgen_logs')))


class _ColorFormatter(logging.Formatter):
    """控制台彩色格式化器。"""

    _COLORS = {
        logging.DEBUG: '\033[36m',     # 青色
        logging.INFO: '\033[32m',      # 绿色
        logging.WARNING: '\033[33m',   # 黄色
        logging.ERROR: '\033[31m',     # 红色
        logging.CRITICAL: '\033[35m',  # 紫色
    }
    _RESET = '\033[0m'

    def format(self, record: logging.LogRecord) -> str:
        color = self._COLORS.get(record.levelno, '')
        record.levelname = f'{color}{record.levelname:<7}{self._RESET}'
        return super().format(record)


def _configure_root() -> None:
    """配置 root logger（仅执行一次）。"""
    global _CONFIGURED
    if _CONFIGURED:
        return

    raw_level = os.environ.get('BIDGEN_LOG_LEVEL', 'INFO')
    try:
        level = level_from_name(raw_level)
    except IllegalLogLevelName as exc:
        # 配置写错不该阻断标书生成：记录后回退默认级别
        logging.getLogger('bidgen').warning('日志级别配置被拒（%s），回退 INFO', exc)
        level = _DEFAULT_LEVEL

    root = logging.getLogger('bidgen')
    root.setLevel(level)
    root.propagate = False  # 避免向 root logger 重复传播

    fmt = '%(asctime)s %(levelname)s [%(name)s] %(message)s'
    datefmt = '%H:%M:%S'

    # 控制台 handler
    console = logging.StreamHandler(sys.stdout)
    console.setLevel(level)
    console.setFormatter(_ColorFormatter(fmt, datefmt))
    root.addHandler(console)

    # 文件 handler（按日轮转，保留 14 天）
    try:
        _LOG_DIR.mkdir(parents=True, exist_ok=True)
        file_handler = logging.handlers.TimedRotatingFileHandler(
            _LOG_DIR / 'bidgen.log',
            when='midnight',
            backupCount=14,
            encoding='utf-8',
        )
        file_handler.setLevel(level)
        file_handler.setFormatter(logging.Formatter(fmt, datefmt))
        root.addHandler(file_handler)
    except OSError:
        # 日志目录不可写时降级为仅控制台输出
        pass

    _CONFIGURED = True


def get_logger(name: str) -> logging.Logger:
    """获取模块 logger。

    Args:
        name: 通常传 __name__

    Returns:
        配置好的 Logger 实例
    """
    _configure_root()
    if not name.startswith('bidgen'):
        name = f'bidgen.{name}'
    return logging.getLogger(name)
