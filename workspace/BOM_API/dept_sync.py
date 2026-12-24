"""部门文件夹同步:把导出文件复制到 99_Share\\04_IT 下对应部门目录。

存放结构(重要):部门文件夹里的每个文件都套一层"同名文件夹",例如:
    Supply_Chain_Department\\K3_Customer_Master\\K3_Customer_Master.xlsx
    Warehouse_Department\\K3_DeliveryNotice\\K3_DeliveryNotice.xlsx

部门归属判定:
    1. FILE_DEPARTMENTS 固定归属 → 直接写入(同名文件夹不存在会自动创建);
    2. 部门文件夹里已存在"同名文件夹"(文件名去掉 .xlsx) → 写入该同名文件夹;
    3. 兼容旧布局:部门文件夹里直接有同名 xlsx → 直接覆盖该文件;
    4. 都没有 → 跳过(未分配部门)。
"""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

DEPT_ROOT = r"\\192.168.1.181\99_Share\04_IT"
DEPARTMENTS = ("Sales_Department", "Supply_Chain_Department", "Warehouse_Department", "Finance_Department")

# 程序输出名 → 部门文件夹中实际使用的名字（同名文件夹名/文件名；用户手工改名后在此添加）
FILE_ALIASES: dict[str, str] = {
    # 英文版销售出库单放进 "K3_Sales_Deliveries" 同名文件夹（与中文版共用文件夹名）
    "k3_sales_deliveries_en.xlsx": "k3_sales_deliveries.xlsx",
    # 生产入库单放进 "K3_Data_Production_Receipts_MTD" 同名文件夹
    "k3_production_receipts.xlsx": "k3_data_production_receipts_mtd.xlsx",
    # 采购订单2024放进 "K3_Purchase_Orders" 同名文件夹
    "k3_purchaseorder_2026.xlsx": "k3_purchase_orders.xlsx",
}

# 固定部门归属：即使部门文件夹里还没有同名文件夹/文件，也会同步并创建同名文件夹
FILE_DEPARTMENTS = {
    "k3_deliverynotice.xlsx": "Warehouse_Department",
    "productionreport.xlsx": "Warehouse_Department",
    "receivables.xlsx": "Supply_Chain_Department",
    "k3_salesorders.xlsx": "Supply_Chain_Department",
    "k3_sales_deliveries.xlsx": "Warehouse_Department",        # 中文版只给仓库
    "k3_sales_deliveries_en.xlsx": "Supply_Chain_Department",  # 英文版只给供应链
    "k3_production_receipts.xlsx": "Supply_Chain_Department",  # 生产入库单同时放供应链
    "k3_payables.xlsx": "Finance_Department",                  # 应付单放财务
    "k3_purchaseorder_2026.xlsx": "Supply_Chain_Department",   # 采购订单2024放供应链
    "k3_purchase_contracts.xlsx": "Supply_Chain_Department",  # 采购合同放供应链
    "miscellaneous delivery list.xlsx": "Supply_Chain_Department",  # 其他出库单放供应链
}

_IS_WSL = sys.platform.startswith("linux")
_CMD = "cmd.exe" if _IS_WSL else "cmd"
_RUN_CWD = "/mnt/c" if _IS_WSL else None


def _run(args: list[str], timeout: int = 60) -> subprocess.CompletedProcess:
    return subprocess.run(
        args,
        cwd=_RUN_CWD,
        capture_output=True,
        text=True,
        encoding="gbk",
        errors="replace",
        timeout=timeout,
    )


def _to_win_path(p) -> str:
    """把 WSL 路径转换为 Windows 路径；原生 Windows 直接返回。"""
    if not _IS_WSL:
        return str(p).replace("/", "\\")
    try:
        r = subprocess.run(
            ["wslpath", "-w", str(p)],
            capture_output=True, text=True, timeout=10,
        )
        if r.returncode == 0 and r.stdout.strip():
            return r.stdout.strip()
    except Exception:  # noqa: BLE001
        pass
    return str(p).replace("/", "\\")


def _list_subdirs(folder: str) -> set[str]:
    """返回部门文件夹下所有子目录（同名文件夹）名，小写。"""
    # WSL 下不能给 UNC 路径加引号，否则 cmd 会报“指定的路径无效”
    r = _run([_CMD, "/c", "dir", folder, "/b", "/ad"])
    if r.returncode != 0:
        return set()
    return {
        line.strip().lower()
        for line in (r.stdout or "").splitlines()
        if line.strip()
    }


def _list_files(folder: str) -> set[str]:
    """返回部门文件夹下直接的 xlsx/xls 文件名（旧布局兼容），小写。"""
    r = _run([_CMD, "/c", "dir", folder, "/b", "/a-d"])
    if r.returncode != 0:
        return set()
    return {
        line.strip().lower()
        for line in (r.stdout or "").splitlines()
        if line.strip().lower().endswith((".xlsx", ".xls"))
    }


def sync_files_to_departments(files, root: str = DEPT_ROOT, logger=print) -> dict:
    """把 files 同步到 04_IT 下对应部门文件夹的同名子文件夹中。

    返回 {"copied": 成功复制次数, "files": [...], "log": "..."}。
    """
    dept_subdirs = {
        dept: _list_subdirs(f"{root}\\{dept}")
        for dept in DEPARTMENTS
    }
    dept_files = {
        dept: _list_files(f"{root}\\{dept}")
        for dept in DEPARTMENTS
    }
    scanned = {dept: len(names) for dept, names in dept_subdirs.items()}
    logger(f"[部门同步] 已扫描部门文件夹(同名文件夹数): {scanned}")

    copied = 0
    copied_files: list[str] = []
    log_lines: list[str] = []

    for f in files:
        src = Path(f)
        name = src.name
        stem = src.stem
        dst_name = name

        forced_dept = FILE_DEPARTMENTS.get(name.lower())
        alias = FILE_ALIASES.get(name.lower())
        alias_stem = Path(alias).stem if alias else None
        alias_stem_key = alias_stem.lower() if alias_stem else None
        if forced_dept:
            targets = [(forced_dept, "wrapped")]
        else:
            targets = []
            for dept in DEPARTMENTS:
                if stem.lower() in dept_subdirs[dept]:
                    targets.append((dept, "wrapped"))
                elif alias_stem_key and alias_stem_key in dept_subdirs[dept]:
                    targets.append((dept, "wrapped"))
                elif name.lower() in dept_files[dept]:
                    targets.append((dept, "direct"))
                elif alias and alias in dept_files[dept]:
                    dst_name = alias
                    targets.append((dept, "direct"))

        if not targets:
            line = f"未分配部门，跳过: {name}"
            log_lines.append(line)
            continue

        for dept, style in targets:
            try:
                if style == "wrapped":
                    # 有别名时用别名对应的文件夹名（如 _EN 版放进 K3_Sales_Deliveries 文件夹）
                    folder_stem = alias_stem if alias_stem else stem
                    dst_dir = f"{root}\\{dept}\\{folder_stem}"
                    # 确保同名文件夹存在（分开传参，避免 WSL 下引号问题）
                    _run([_CMD, "/c", "if", "not", "exist", dst_dir, "mkdir", dst_dir])
                    dst = f"{dst_dir}\\{dst_name}"
                else:
                    dst = f"{root}\\{dept}\\{dst_name}"
                # 分开传参，避免 WSL 下引号导致 cmd 无法识别 UNC 路径
                r = _run([_CMD, "/c", "copy", "/Y", _to_win_path(src), dst])
            except Exception as exc:  # noqa: BLE001
                line = f"失败 {name} -> {dept}: {exc}"
            else:
                if r.returncode == 0:
                    copied += 1
                    if style == "wrapped":
                        folder_stem = alias_stem if alias_stem else stem
                        copied_files.append(f"{dept}\\{folder_stem}\\{dst_name}")
                        line = f"{name} -> {dept}\\{folder_stem}"
                    else:
                        copied_files.append(f"{dept}\\{dst_name}")
                        line = f"{name} -> {dept}"
                else:
                    detail = ((r.stdout or "") + (r.stderr or "")).strip().splitlines()
                    line = f"失败 {name} -> {dept}: {detail[0] if detail else '未知错误'}"
            log_lines.append(line)

    for line in log_lines:
        logger(f"[部门同步] {line}")

    if copied:
        logger(f"[部门同步] 完成，成功更新 {copied} 个文件")
    else:
        logger("[部门同步] 没有需要更新的部门文件")

    return {"copied": copied, "files": copied_files, "log": "\n".join(log_lines)}
