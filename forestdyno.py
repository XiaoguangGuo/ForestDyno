#!/usr/bin/env python3
"""
多功能 Flatfile 处理工具

使用方法:
  python forestdyno.py <命令> [选项]

命令:
  python forestdyno.py generate    生成全新的 Flatfile。
  python forestdyno.py merge       合并现有的 SKU 为父子变体 (待实现)。
  python forestdyno.py update      修改现有的 SKU (待实现)。

示例:
  # 生成 Flatfile，使用默认配置
  python forestdyno.py generate

  # 查看 generate 命令的帮助
  python forestdyno.py generate --help

  # 使用详细日志模式运行 merge 命令
  python forestdyno.py merge -v

"""
import argparse
import logging
import re
from pathlib import Path
from typing import Dict, Optional, Tuple, Any, List
import time
from abc import ABC, abstractmethod

import yaml
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string

LOG = logging.getLogger("forestdyno")

# =============================================================================
# 1. 共享工具函数 (Shared Utilities)
#    这些函数可以被所有任务类通用。
# =============================================================================

def setup_logging(verbose: bool = False):
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(format="%(asctime)s [%(levelname)s] %(message)s", level=level)

def load_yaml(yaml_path: Path) -> dict:
    LOG.info("Loading YAML: %s", yaml_path)
    with open(yaml_path, "r", encoding="utf-8") as f:
        data = yaml.safe_load(f)
    if not isinstance(data, dict):
        raise ValueError("YAML root should be a mapping/dict")
    return data

def normalize_name(s: str) -> str:
    """Normalize header/field names for fuzzy matching."""
    return re.sub(r"[\s_\-#]+", "", s or "").strip().lower()

def find_header_row_and_map(ws, prefer_row: int = 3, search_max_row: int = 10) -> Tuple[int, Dict[str, int]]:
    """找到 header 行并返回 header->col_index 映射"""
    def build_map(row):
        header_map = {}
        for cell in row:
            val = cell.value
            if val is None:
                continue
            header_map[str(val).strip()] = cell.column
        return header_map

    max_row_in_scan = min(ws.max_row, search_max_row)
    try_rows = list(range(1, max_row_in_scan + 1))
    if prefer_row in try_rows:
        try_rows.remove(prefer_row)
        try_rows.insert(0, prefer_row)

    for r in try_rows:
        row_cells = list(ws[r])
        header_map = build_map(row_cells)
        keys_norm = [normalize_name(k) for k in header_map.keys()]
        if any(k in ("itemsellersku", "sellersku", "itemsku", "sku") or "sku" in k for k in keys_norm):
            LOG.debug("Found header row at row %s", r)
            norm_map = {}
            for raw_name, col in header_map.items():
                col_index = column_index_from_string(col) if isinstance(col, str) else int(col)
                norm_map[raw_name] = col_index
            return r, norm_map

    LOG.warning("Using prefer_row=%s as header (fallback)", prefer_row)
    row_cells = list(ws[prefer_row]) if prefer_row <= ws.max_row else []
    header_map = build_map(row_cells)
    norm_map = {}
    for raw_name, col in header_map.items():
        col_index = column_index_from_string(col) if isinstance(col, str) else int(col)
        norm_map[raw_name] = col_index
    return prefer_row, norm_map


def build_header_lookup(header_map: Dict[str, int]) -> Dict[str, Tuple[str, int]]:
    """构建归一化的列名查找表"""
    lookup = {}
    for raw, idx in header_map.items():
        lookup[normalize_name(raw)] = (raw, idx)
    return lookup


def find_column_by_field(lookup: Dict[str, Tuple[str, int]], field_name: str) -> Optional[Tuple[str, int]]:
    """模糊查找列"""
    key = normalize_name(field_name)
    if key in lookup:
        return lookup[key]
    for nk, (raw, idx) in lookup.items():
        if key in nk or nk in key:
            return raw, idx
    return None

# =============================================================================
# 2. 任务基类与具体实现 (Task Base Class and Implementations)
# =============================================================================

class Task(ABC):
    """所有任务的抽象基类"""
    def __init__(self, args: argparse.Namespace):
        self.args = args

    @abstractmethod
    def run(self):
        """执行任务的入口点"""
        pass

# ---------------------------
# 任务一：生成全新 Flatfile
# ---------------------------
_PACK_PATTERNS = [
    re.compile(r"(?i)(\d+)\s*(?:pack|pcs|packs|pieces)\b"),
    re.compile(r"(?i)(?:pack|pcs|packs|pieces)\s*(\d+)\b"),
    re.compile(r"(?i)(?:pack|pcs|packs|pieces)(\d+)\b"),
]

def extract_pack_count_from_sku(sku_text: str) -> Optional[int]:
    if not sku_text: return None
    s = sku_text.replace("–", "-").replace("—", "-")
    for pat in _PACK_PATTERNS:
        m = pat.search(s)
        if m:
            try: return int(m.group(1))
            except Exception: continue
    return None

def parse_size_rules(yaml_cfg: dict) -> List[Tuple[int, int, str]]:
    rules = []
    size_weight_rules = yaml_cfg.get("size_weight_rules", [])
    if not isinstance(size_weight_rules, list):
        LOG.warning("size_weight_rules is not a list")
        return []
    for rule in size_weight_rules:
        template, conditions = rule.get("template", ""), rule.get("conditions", {})
        if not template: continue
        if "size_contains" in conditions and isinstance(conditions["size_contains"], list):
            for num in conditions["size_contains"]:
                try: rules.append((int(num), int(num), template))
                except (ValueError, TypeError): continue
        elif "size_range" in conditions and isinstance(conditions["size_range"], dict):
            try:
                min_v = int(conditions["size_range"].get("min", 0))
                max_v = int(conditions["size_range"].get("max", 999999))
                rules.append((min_v, max_v, template))
            except (ValueError, TypeError): continue
    return rules

def determine_template_by_pack_count(pack_count: int, yaml_cfg: dict) -> Optional[str]:
    if pack_count is None: return None
    rules = parse_size_rules(yaml_cfg)
    for min_v, max_v, template in rules:
        if min_v <= pack_count <= max_v:
            return template
    return None

class GenerateTask(Task):
    """封装“生成全新Flatfile”的核心逻辑"""
    
    def __init__(self, args):
        super().__init__(args)
        self.yaml_cfg = None
        self.wb = None
        self.ws = None
        self.header_row_idx = -1
        self.header_lookup = {}
        self.field_col_map = {}
        self.item_sku_col_idx = None
        self.size_col_idx = None

    def run(self):
        """执行填充和保存的完整流程"""
        LOG.info("🚀 Starting: Generate New Flatfile Task")
        self.yaml_cfg = load_yaml(self.args.yaml)
        start_time = time.time()
        
        self._load_workbook()
        load_time = time.time()
        LOG.info("✓ Workbook loaded in %.2fs", load_time - start_time)
        
        self._prepare_mappings()
        
        process_start = time.time()
        filled_rows, skipped_rows = self._process_rows()
        process_time = time.time() - process_start
        LOG.info("✓ Processed %d rows in %.2fs (%.0f rows/sec)", 
                 filled_rows, process_time, filled_rows/process_time if process_time > 0 else 0)

        save_start = time.time()
        self._save_workbook()
        save_time = time.time() - save_start
        
        total_time = time.time() - start_time
        LOG.info("✓ Saved in %.2fs", save_time)
        LOG.info("✅ Total time: %.2fs (Load: %.1fs, Process: %.1fs, Save: %.1fs)", 
                 total_time, load_time - start_time, process_time, save_time)
        LOG.info("📊 Summary: %d rows filled, %d rows skipped", filled_rows, skipped_rows)

    def _load_workbook(self):
        LOG.info("⏳ Loading workbook: %s", self.args.template.name)
        self.wb = load_workbook(self.args.template, keep_vba=True, data_only=False)
        target_sheet_name = next((s for s in self.wb.sheetnames if s.lower() == "template"), None)
        if not target_sheet_name:
            raise RuntimeError(f"Cannot find a sheet named 'Template'. Available: {self.wb.sheetnames}")
        self.ws = self.wb[target_sheet_name]
        LOG.info("📄 Using sheet: '%s'", target_sheet_name)

    def _prepare_mappings(self):
        self.header_row_idx, header_map = find_header_row_and_map(self.ws)
        self.header_lookup = build_header_lookup(header_map)
        
        fields_cfg = self.yaml_cfg.get("fields", {})
        required_fields = []
        if isinstance(fields_cfg, list):
            for item in fields_cfg:
                if isinstance(item, dict) and item.get("required") and item.get("name"):
                    required_fields.append(item["name"])
        elif isinstance(fields_cfg, dict):
            for f_name, f_cfg in fields_cfg.items():
                if (isinstance(f_cfg, dict) and f_cfg.get("required")) or f_cfg:
                    required_fields.append(f_name)
        
        LOG.info("📋 Required fields from YAML: %d", len(required_fields))
        for field in required_fields:
            found = find_column_by_field(self.header_lookup, field)
            if found: self.field_col_map[field] = found[1]
            else: LOG.debug("Field '%s' not found in template", field)

        sku_candidates = ["item_sku", "sellersku", "feed_product_item_sku", "itemsku", "seller sku", "seller_sku", "sku"]
        self.item_sku_col_idx = next((c[1] for c in (find_column_by_field(self.header_lookup, n) for n in sku_candidates) if c), None)
        if self.item_sku_col_idx is None: raise RuntimeError("Cannot locate SKU column")
        LOG.info("📌 SKU column found (col %d)", self.item_sku_col_idx)

        size_candidates = ["size_name", "size", "package_size"]
        self.size_col_idx = next((c[1] for c in (find_column_by_field(self.header_lookup, n) for n in size_candidates) if c), None)
        if self.size_col_idx: LOG.info("📌 Size column found (col %d)", self.size_col_idx)
        
    def _process_rows(self) -> Tuple[int, int]:
        first_data_row = self.header_row_idx + 1
        total_rows = self.ws.max_row - first_data_row + 1
        LOG.info("🔄 Processing %d rows (%d to %d)...", total_rows, first_data_row, self.ws.max_row)
        
        filled, skipped = 0, 0
        for r in range(first_data_row, self.ws.max_row + 1):
            if (r - first_data_row) % 50 == 0 and r > first_data_row:
                LOG.info("  Progress: %.1f%%", (r - first_data_row) / total_rows * 100)
            
            sku_val = self.ws.cell(row=r, column=self.item_sku_col_idx).value
            if sku_val is None or str(sku_val).strip() == "":
                skipped += 1
                continue

            self._fill_single_row(r, str(sku_val).strip())
            filled += 1
        return filled, skipped

    def _fill_single_row(self, r: int, sku_text: str):
        template_values = self.yaml_cfg.get("template_values", {})
        for field, col_idx in self.field_col_map.items():
            value = template_values.get(field)
            if value is not None:
                self.ws.cell(row=r, column=col_idx, value=value)
        
        pack_count = extract_pack_count_from_sku(sku_text)
        if pack_count is None: return
        
        if self.size_col_idx:
            self.ws.cell(row=r, column=self.size_col_idx, value=f"{pack_count} Pack")
        
        template_name = determine_template_by_pack_count(pack_count, self.yaml_cfg)
        if template_name:
            template_data = self.yaml_cfg.get(template_name, {})
            if isinstance(template_data, dict):
                for target_field, v in template_data.items():
                    found = find_column_by_field(self.header_lookup, target_field)
                    if found: self.ws.cell(row=r, column=found[1], value=v)
    
    def _save_workbook(self):
        LOG.info("💾 Saving workbook...")
        self.wb.save(str(self.args.template))


# ---------------------------
# 任务二：合并SKU为父子变体 (预留位置)
# ---------------------------
class MergeVariationsTask(Task):
    """用于合并SKU为父子变体的任务类"""
    def run(self):
        LOG.info("🚀 Starting: Merge Variations Task")
        # 1. 加载规则 YAML (self.args.yaml)
        # 2. 加载需要处理的 Excel/CSV 文件 (self.args.input_file)
        # 3. 根据规则执行父子变体合并逻辑
        # 4. 生成或修改文件并保存
        LOG.warning("功能待实现 (Function not implemented yet).")
        print(f"YAML config for merge: {self.args.yaml}")
        print(f"Input file for merge: {self.args.input_file}")
        # 在这里添加您的具体实现...


# ---------------------------
# 任务三：修改现有SKU (预留位置)
# ---------------------------
class UpdateSkuTask(Task):
    """用于修改现有SKU的任务类"""
    def run(self):
        LOG.info("🚀 Starting: Update SKU Task")
        # 1. 加载规则 YAML (self.args.yaml)
        # 2. 加载需要处理的 Excel/CSV 文件 (self.args.input_file)
        # 3. 根据规则对SKU进行批量修改
        # 4. 保存文件
        LOG.warning("功能待实现 (Function not implemented yet).")
        print(f"YAML config for update: {self.args.yaml}")
        print(f"Input file for update: {self.args.input_file}")
        # 在这里添加您的具体实现...


# =============================================================================
# 3. 主程序入口与命令行解析 (Main Entrypoint & CLI Parsing)
# =============================================================================

def main():
    parser = argparse.ArgumentParser(
        description="多功能 Flatfile 处理工具",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    # 通用选项
    parser.add_argument("--verbose", "-v", action="store_true", help="启用详细日志")

    subparsers = parser.add_subparsers(dest="command", required=True, help="可执行的命令")

    # --- `generate` 命令的解析器 ---
    p_generate = subparsers.add_parser("generate", help="生成全新的 Flatfile", description="根据 YAML 规则填充一个 .xlsm 模板文件。")
    p_generate.add_argument("--yaml", "-y", type=Path, 
                            default=Path(r"E:\NewOperation\FlatFiles2025\Switches_Flatfiles_Required (1).yaml"),
                            help="YAML 配置文件路径")
    p_generate.add_argument("--template", "-t", type=Path,
                            default=Path(r"E:\NewOperation\FlatFiles2025\Template_for_AI\ELECTRONIC_SWITCH - 副本.xlsm"),
                            help="模板 .xlsm 文件路径")
    p_generate.set_defaults(task_class=GenerateTask)

    # --- `merge` 命令的解析器 ---
    p_merge = subparsers.add_parser("merge", help="合并 SKU 为父子变体", description="读取一个包含 SKU 的文件，并根据规则创建父子变体关系。")
    p_merge.add_argument("--yaml", "-y", type=Path, required=True, help="变体规则 YAML 配置文件路径")
    p_merge.add_argument("--input-file", "-i", type=Path, required=True, help="包含待合并SKU的输入文件路径 (Excel/CSV)")
    p_merge.set_defaults(task_class=MergeVariationsTask)

    # --- `update` 命令的解析器 ---
    p_update = subparsers.add_parser("update", help="修改现有 SKU", description="读取一个包含 SKU 的文件，并根据规则批量修改字段。")
    p_update.add_argument("--yaml", "-y", type=Path, required=True, help="修改规则 YAML 配置文件路径")
    p_update.add_argument("--input-file", "-i", type=Path, required=True, help="包含待修改SKU的输入文件路径 (Excel/CSV)")
    p_update.set_defaults(task_class=UpdateSkuTask)

    args = parser.parse_args()
    setup_logging(args.verbose)

    # 根据选择的命令，实例化对应的任务类并执行
    try:
        task_instance = args.task_class(args)
        task_instance.run()
        LOG.info("✅ Task '%s' completed successfully.", args.command)
        return 0
    except Exception as e:
        LOG.error("❌ Task '%s' failed: %s", args.command, e, exc_info=args.verbose)
        return 1

if __name__ == "__main__":
    exit(main())