#  从 review_skills/ 目录加载审查 skill 的 markdown 文件

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Skill加载服务：从review_skills目录加载skill文件
解析markdown frontmatter，提取cause_category和skill内容
"""

import os
import re
import logging
from typing import List, Dict, Optional, Tuple

logger = logging.getLogger(__name__)


class ReviewSkill:
    """单个review skill"""
    def __init__(self, name: str, description: str, cause_category: str, content: str, file_path: str):
        self.name = name
        self.description = description
        self.cause_category = cause_category  # 这就是输出JSON中category应该用的值
        self.content = content  # skill的完整markdown内容（不含frontmatter）
        self.file_path = file_path
    
    def __repr__(self):
        return f"ReviewSkill(name={self.name}, cause_category={self.cause_category})"


def load_skills(skill_dir: str) -> List[ReviewSkill]:
    """
    从指定目录加载所有skill文件
    
    Args:
        skill_dir: skill文件所在目录路径
        
    Returns:
        ReviewSkill列表
    """
    skills = []
    
    if not os.path.exists(skill_dir):
        logger.warning(f"Skill目录不存在: {skill_dir}")
        return skills
    
    # 查找所有.md文件
    md_files = [f for f in os.listdir(skill_dir) if f.endswith('.md')]
    logger.info(f"在 {skill_dir} 中找到 {len(md_files)} 个skill文件")
    
    for md_file in sorted(md_files):
        file_path = os.path.join(skill_dir, md_file)
        try:
            skill = _parse_skill_file(file_path)
            if skill:
                skills.append(skill)
                logger.info(f"加载skill: {skill.name} (cause_category={skill.cause_category})")
        except Exception as e:
            logger.error(f"解析skill文件 {md_file} 失败: {str(e)}")
    
    return skills


def find_skill_batches(skill_dir: str) -> List[str]:
    """
    SKILL_DIR内のスキルセットバッチ（レビュー番号ディレクトリ）一覧を返す
    バッチディレクトリ名 = レビュー番号（例: R20260928_153012_ab12）
    複数ユーザーが同時にスキル作成してもバッチごとに独立管理される

    Returns:
        レビュー番号のリスト（名前降順 = 新しい順）
    """
    if not os.path.isdir(skill_dir):
        return []
    batches = [
        d for d in os.listdir(skill_dir)
        if d.startswith("R") and os.path.isdir(os.path.join(skill_dir, d))
    ]
    return sorted(batches, reverse=True)


def load_latest_skills(skill_dir: str) -> Tuple[List[ReviewSkill], Optional[str]]:
    """
    最新のスキルセットバッチからskillsをロードする
    （スキルが1つもないバッチはスキップして、次に新しいバッチを探す）

    Returns:
        (skills, レビュー番号) — スキルセットが無い場合は ([], None)
    """
    for batch in find_skill_batches(skill_dir):
        skills = load_skills(os.path.join(skill_dir, batch))
        if skills:
            return skills, batch
    return [], None


def _parse_skill_file(file_path: str) -> ReviewSkill:
    """
    解析单个skill markdown文件
    
    文件格式：
    ---
    name: skill-name
    description: "..."
    version: "1.0"
    category: review
    cause_category: "内容確認・Contents Confirmation"
    ---
    
    # Skill标题
    
    Skill正文内容...
    """
    with open(file_path, 'r', encoding='utf-8') as f:
        raw_content = f.read()
    
    # 解析YAML frontmatter
    frontmatter_match = re.match(r'^---\s*\n(.*?)\n---\s*\n', raw_content, re.DOTALL)
    if not frontmatter_match:
        logger.warning(f"文件 {file_path} 没有YAML frontmatter，跳过")
        return None
    
    frontmatter_str = frontmatter_match.group(1)
    skill_content = raw_content[frontmatter_match.end():]
    
    # 简单解析YAML（不用pyyaml库，手动解析关键字段）
    name = _extract_yaml_value(frontmatter_str, 'name')
    description = _extract_yaml_value(frontmatter_str, 'description')
    cause_category = _extract_yaml_value(frontmatter_str, 'cause_category')
    
    if not cause_category:
        logger.warning(f"文件 {file_path} 没有cause_category字段，跳过")
        return None
    
    if not name:
        name = os.path.splitext(os.path.basename(file_path))[0]
    
    return ReviewSkill(
        name=name,
        description=description or "",
        cause_category=cause_category,
        content=skill_content.strip(),
        file_path=file_path
    )


def _extract_yaml_value(yaml_str: str, key: str) -> str:
    """
    从简单YAML字符串中提取指定key的值
    支持: key: value 和 key: "value" 格式
    """
    # 匹配 key: "value" 或 key: 'value' 或 key: value
    pattern = rf'{key}:\s*"?([^"\n]*)"?'
    match = re.search(pattern, yaml_str)
    if match:
        value = match.group(1).strip()
        # 去掉可能的引号残留
        if value.startswith('"') and value.endswith('"'):
            value = value[1:-1]
        if value.startswith("'") and value.endswith("'"):
            value = value[1:-1]
        return value
    return ""