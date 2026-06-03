# 自动生成收盘总结

这是一个用于生成每日收盘复盘材料的本地脚本项目。

## 快速测试

运行下面的命令，检查核心脚本和模板是否存在，并验证 Python 脚本可以正常编译：

```powershell
python tests\smoke_test.py
```

测试通过时会输出：

```text
Smoke test passed: required files exist and Python scripts compile.
```

## 常用入口

```powershell
powershell -ExecutionPolicy Bypass -File scripts\run_daily_close_review.ps1
```

也可以单独运行 Python 脚本：

```powershell
python scripts\fetch_market_data.py --date 20260603
python scripts\generate_close_review.py --date 20260603
```
