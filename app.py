import atexit
import json
import os
import shutil
import sys
import tempfile
import threading
import time
import uuid
import zipfile
from collections import Counter, deque

from flask import Flask, jsonify, render_template, request, send_file
from lxml import etree
from werkzeug.exceptions import RequestEntityTooLarge


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"
STYLE_REFERENCE_TAGS = {
    "pStyle", "rStyle", "tblStyle", "numStyleLink", "styleLink", "defaultTableStyle",
}
STYLE_DEPENDENCY_TAGS = STYLE_REFERENCE_TAGS | {"basedOn", "next", "link"}
STYLE_PARTS = ("word/styles.xml", "word/stylesWithEffects.xml")
NUMBERING_PART = "word/numbering.xml"
STYLE_CONTAINERS = {
    W + "p": ("paragraph", W + "pPr", W + "pStyle", "paragraphs"),
    W + "r": ("character", W + "rPr", W + "rStyle", "runs"),
    W + "tbl": ("table", W + "tblPr", W + "tblStyle", "tables"),
}
STORY_ROOTS = {W + name for name in (
    "document", "hdr", "ftr", "footnotes", "endnotes", "comments",
)}
HISTORY_TAGS = {W + name for name in (
    "del", "moveFrom", "pPrChange", "rPrChange", "tblPrChange", "tblPrExChange",
    "trPrChange", "tcPrChange", "sectPrChange", "numberingChange", "tblGridChange",
)}

# Generous enough for image-heavy business files, but bounded against ZIP bombs.
MAX_UPLOAD_BYTES = 250 * 1024 * 1024
MAX_ZIP_ENTRIES = 10_000
MAX_ZIP_UNCOMPRESSED_BYTES = 1024 * 1024 * 1024
MAX_ZIP_ENTRY_BYTES = 512 * 1024 * 1024
MAX_COMPRESSION_RATIO = 500
RESULT_TTL_SECONDS = 2 * 60 * 60


class DocumentValidationError(ValueError):
    pass


def get_resource_path():
    """获取资源文件路径（兼容 PyInstaller 打包）。"""
    if getattr(sys, "frozen", False):
        return sys._MEIPASS
    return os.path.dirname(os.path.abspath(__file__))


app = Flask(
    __name__,
    template_folder=os.path.join(get_resource_path(), "templates"),
)
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_BYTES

PROCESSED_FILES = {}
PROCESSED_FILES_LOCK = threading.RLock()


def _new_xml_parser():
    return etree.XMLParser(
        resolve_entities=False,
        no_network=True,
        recover=False,
        huge_tree=False,
        remove_blank_text=False,
    )


def _parse_xml(data, part_name):
    try:
        return etree.fromstring(data, parser=_new_xml_parser())
    except (etree.XMLSyntaxError, ValueError) as exc:
        raise DocumentValidationError(f"Word XML 部件损坏：{part_name}") from exc


def _is_xml_part(info):
    return (
        not info.is_dir()
        and info.filename.startswith("word/")
        and info.filename.lower().endswith(".xml")
    )


def validate_docx(doc_path):
    """校验 DOCX 容器并拒绝异常压缩包。"""
    if not zipfile.is_zipfile(doc_path):
        raise DocumentValidationError("文件不是有效的 .docx 文档")

    try:
        with zipfile.ZipFile(doc_path, "r") as archive:
            infos = archive.infolist()
            names = {info.filename for info in infos}
            required = {"[Content_Types].xml", "word/document.xml", "word/styles.xml"}
            if not required.issubset(names):
                raise DocumentValidationError("文件缺少必要的 Word 文档部件")
            if len(infos) > MAX_ZIP_ENTRIES:
                raise DocumentValidationError("文档包含过多内部文件")

            total_size = 0
            for info in infos:
                if info.flag_bits & 0x1:
                    raise DocumentValidationError("不支持加密的 .docx 文档")
                normalized = info.filename.replace("\\", "/")
                if normalized.startswith("/") or ".." in normalized.split("/"):
                    raise DocumentValidationError("文档包含不安全的内部路径")
                if info.file_size > MAX_ZIP_ENTRY_BYTES:
                    raise DocumentValidationError("文档中的单个部件过大")
                total_size += info.file_size
                if total_size > MAX_ZIP_UNCOMPRESSED_BYTES:
                    raise DocumentValidationError("文档解压后的总体积过大")
                if info.compress_size and info.file_size / info.compress_size > MAX_COMPRESSION_RATIO:
                    raise DocumentValidationError("文档压缩比异常，已拒绝处理")

            _parse_xml(archive.read("[Content_Types].xml"), "[Content_Types].xml")
            _parse_xml(archive.read("word/styles.xml"), "word/styles.xml")
    except zipfile.BadZipFile as exc:
        raise DocumentValidationError("文件不是有效的 .docx 文档") from exc


def _read_style_catalog(doc_path):
    with zipfile.ZipFile(doc_path, "r") as archive:
        root = _parse_xml(archive.read("word/styles.xml"), "word/styles.xml")
        settings = _read_optional_xml(archive, "word/settings.xml")

    styles = []
    by_id = {}
    by_name = {}
    defaults = {}
    for element in root.findall(f"{W}style"):
        style_id = element.get(f"{W}styleId")
        if not style_id:
            continue
        name_element = element.find(f"{W}name")
        name = (
            name_element.get(f"{W}val")
            if name_element is not None and name_element.get(f"{W}val")
            else style_id
        )
        style_type = element.get(f"{W}type", "paragraph")
        item = {
            "id": style_id,
            "name": name,
            "type": style_type,
            "default": element.get(f"{W}default") in {"1", "true", "on"},
            "element": element,
        }
        styles.append(item)
        by_id[style_id] = item
        by_name.setdefault(name.casefold(), []).append(item)
        if item["default"] and style_type not in defaults:
            defaults[style_type] = style_id

    table_default = _property_value(settings, W + "defaultTableStyle")
    if table_default in by_id and by_id[table_default]["type"] == "table":
        defaults["table"] = table_default

    return {
        "root": root,
        "styles": styles,
        "by_id": by_id,
        "by_name": by_name,
        "defaults": defaults,
    }


def _read_optional_xml(archive, part):
    try:
        return _parse_xml(archive.read(part), part)
    except KeyError:
        return None


def _property_value(element, path):
    prop = element.find(path) if element is not None else None
    return prop.get(W + "val") if prop is not None else None


def _is_current_content(element):
    return all(parent.tag not in HISTORY_TAGS for parent in element.iterancestors())


def _applied_style(element, catalog, container):
    style_type, properties, style_tag, _ = container
    style_id = _property_value(element, properties + "/" + style_tag)
    item = catalog["by_id"].get(style_id)
    if item and item["type"] == style_type:
        return style_id
    return catalog["defaults"].get(style_type)


def _scan_style_usage(archive, catalog):
    """统计套用在内容上的样式，并单独收集需要保留的结构引用。"""
    counts = Counter()
    style_refs = set()
    number_refs = set()
    ref_tags = {W + name for name in STYLE_REFERENCE_TAGS}
    tags = tuple(set(STYLE_CONTAINERS) | ref_tags | {W + "numId"})

    try:
        for info in archive.infolist():
            if not _is_xml_part(info) or info.filename in (*STYLE_PARTS, NUMBERING_PART):
                continue
            with archive.open(info, "r") as stream:
                try:
                    context = etree.iterparse(
                        stream, events=("start", "end"), tag=tags,
                        resolve_entities=False, no_network=True, recover=False,
                    )
                    current_story = None
                    for event, element in context:
                        if current_story is None:
                            current_story = element.getroottree().getroot().tag in STORY_ROOTS
                        if event != "end":
                            continue
                        if element.tag in ref_tags:
                            style_refs.add(element.get(W + "val"))
                        elif element.tag == W + "numId":
                            number_refs.add(element.get(W + "val"))
                        else:
                            if current_story and _is_current_content(element):
                                style_id = _applied_style(
                                    element, catalog, STYLE_CONTAINERS[element.tag],
                                )
                                if style_id:
                                    counts[style_id] += 1
                            element.clear()
                            # Drop processed siblings without losing enclosing direct properties.
                            parent = element.getparent()
                            previous = element.getprevious()
                            while previous is not None and previous.tag not in {
                                W + "pPr", W + "rPr", W + "tblPr",
                            }:
                                parent.remove(previous)
                                previous = element.getprevious()
                except etree.XMLSyntaxError as exc:
                    raise DocumentValidationError(
                        f"Word XML 部件损坏：{info.filename}"
                    ) from exc
    except zipfile.BadZipFile as exc:
        raise DocumentValidationError("文件不是有效的 .docx 文档") from exc

    return counts, style_refs, number_refs - {None, "0"}


def _dependency_closure(catalog, style_refs, number_refs, numbering, effects):
    by_id = catalog["by_id"]
    keep = set(by_id).intersection(style_refs)
    keep.update(item["id"] for item in catalog["styles"] if item["default"])
    style_queue = deque(keep)
    num_queue = deque(number_refs)
    active_numbers = set(number_refs)
    active_abstracts = set()
    numbers = {} if numbering is None else {
        node.get(W + "numId"): node for node in numbering.findall(W + "num")
    }
    abstracts = {} if numbering is None else {
        node.get(W + "abstractNumId"): node for node in numbering.findall(W + "abstractNum")
    }
    effect_styles = {} if effects is None else {
        node.get(W + "styleId"): node for node in effects.findall(W + "style")
    }
    dependency_tags = {W + name for name in STYLE_DEPENDENCY_TAGS}

    def follow_references(element):
        for node in element.iter():
            value = node.get(W + "val")
            if node.tag in dependency_tags and value in by_id and value not in keep:
                keep.add(value)
                style_queue.append(value)
            elif node.tag == W + "numId" and value not in (None, "0") and value not in active_numbers:
                active_numbers.add(value)
                num_queue.append(value)

    # Document-wide defaults may carry their own numbering/style references.
    for root in (catalog["root"], effects):
        if root is not None:
            defaults = root.find(W + "docDefaults")
            if defaults is not None:
                follow_references(defaults)

    while style_queue or num_queue:
        if style_queue:
            style_id = style_queue.popleft()
            follow_references(by_id[style_id]["element"])
            if style_id in effect_styles:
                follow_references(effect_styles[style_id])
        else:
            number = numbers.get(num_queue.popleft())
            if number is None:
                continue
            follow_references(number)
            abstract_id = _property_value(number, W + "abstractNumId")
            if abstract_id in abstracts and abstract_id not in active_abstracts:
                active_abstracts.add(abstract_id)
                follow_references(abstracts[abstract_id])
    return keep


def analyze_styles_for_cleaning(doc_path):
    catalog = _read_style_catalog(doc_path)
    with zipfile.ZipFile(doc_path, "r") as archive:
        counts, style_refs, number_refs = _scan_style_usage(archive, catalog)
        numbering = _read_optional_xml(archive, NUMBERING_PART)
        effects = _read_optional_xml(archive, STYLE_PARTS[1])
    keep_ids = _dependency_closure(catalog, style_refs | counts.keys(), number_refs, numbering, effects)
    used_names = []
    dependency_names = []
    unused_names = []
    for item in catalog["styles"]:
        if counts[item["id"]]:
            used_names.append(item["name"])
        elif item["id"] in keep_ids:
            dependency_names.append(item["name"])
        else:
            unused_names.append(item["name"])
    return {
        "catalog": catalog,
        "counts": counts,
        "keep_ids": keep_ids,
        "numbering": numbering,
        "effects": effects,
        "total": len(catalog["styles"]),
        "kept": len(used_names) + len(dependency_names),
        "removed": len(unused_names),
        "directly_used_count": len(used_names),
        "used": sorted(used_names, key=str.casefold),
        "dependencies": sorted(dependency_names, key=str.casefold),
        "unused": sorted(unused_names, key=str.casefold),
    }


def collect_used_styles(doc_path):
    """返回内容实际套用的样式名称。"""
    return set(analyze_styles_for_cleaning(doc_path)["used"])


def collect_all_styles(doc_path):
    analysis = analyze_styles_for_cleaning(doc_path)
    counts = analysis["counts"]
    all_styles = [
        {
            "id": item["id"],
            "name": item["name"],
            "type": item["type"],
            "count": counts[item["id"]],
            "status": "used" if counts[item["id"]] else (
                "dependency" if item["id"] in analysis["keep_ids"] else "unused"
            ),
        }
        for item in analysis["catalog"]["styles"]
    ]
    all_styles.sort(
        key=lambda item: (-item["count"], item["name"].casefold(), item["id"])
    )
    return {
        **_style_summary(analysis),
        "all_styles": all_styles,
    }


def _style_summary(analysis):
    return {
        "total": analysis["total"],
        "used_count": analysis["directly_used_count"],
        "directly_used_count": analysis["directly_used_count"],
        "dependency_count": len(analysis["dependencies"]),
        "used": analysis["used"],
        "dependencies": analysis["dependencies"],
        "unused_count": analysis["removed"],
        "unused_sample": analysis["unused"][:50],
    }

def _serialize_xml(root):
    return etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True,
    )


def _rewrite_zip(input_path, output_path, replacements):
    """流式复制未修改的 ZIP 部件，避免把图片等大文件读入内存。"""
    if os.path.abspath(input_path) == os.path.abspath(output_path):
        raise ValueError("输入和输出路径不能相同")
    with zipfile.ZipFile(input_path, "r") as source:
        with zipfile.ZipFile(output_path, "w", allowZip64=True) as target:
            for info in source.infolist():
                if info.filename in replacements:
                    target.writestr(info, replacements[info.filename])
                elif info.is_dir():
                    target.writestr(info, b"")
                else:
                    with source.open(info, "r") as src, target.open(info, "w") as dst:
                        shutil.copyfileobj(src, dst, length=1024 * 1024)


def clean_styles(input_path, output_path, selected_ids=None):
    """删除未使用样式，同时保留默认样式及完整依赖闭包。"""
    validate_docx(input_path)
    analysis = analyze_styles_for_cleaning(input_path)
    catalog = analysis["catalog"]
    keep_ids = analysis["keep_ids"]
    removed_ids = catalog["by_id"].keys() - keep_ids
    if selected_ids is not None:
        selected = set(selected_ids)
        if not selected or not selected <= removed_ids:
            raise DocumentValidationError("请选择当前文档中可清理的样式")
        # Preserving a template style also protects its base, linked styles and numbering.
        if selected != removed_ids:
            keep_ids = _dependency_closure(
                catalog, catalog["by_id"].keys() - selected, set(),
                analysis["numbering"], analysis["effects"],
            )
            removed_ids = selected - keep_ids
            if not removed_ids:
                raise DocumentValidationError("选中样式被其他保留样式依赖，已全部保护")
    for item in catalog["styles"]:
        if item["id"] in removed_ids:
            catalog["root"].remove(item["element"])
    replacements = {"word/styles.xml": _serialize_xml(catalog["root"])}

    effects_root = analysis["effects"]
    if effects_root is not None:
        for element in effects_root.findall(W + "style"):
            if element.get(W + "styleId") in removed_ids:
                effects_root.remove(element)
        replacements[STYLE_PARTS[1]] = _serialize_xml(effects_root)

    numbering = analysis["numbering"]
    if numbering is not None and removed_ids:
        tags = tuple(W + tag for tag in STYLE_REFERENCE_TAGS)
        orphaned_refs = [node for node in numbering.iter(*tags) if node.get(W + "val") in removed_ids]
        if orphaned_refs:
            # Active numbering dependencies are already kept. Detach deleted styles
            # from dormant definitions while preserving numbering IDs and properties.
            for node in orphaned_refs:
                node.getparent().remove(node)
            replacements[NUMBERING_PART] = _serialize_xml(numbering)

    _rewrite_zip(input_path, output_path, replacements)
    return {
        **_style_summary(analysis),
        "removed": len(removed_ids),
        "kept": analysis["total"] - len(removed_ids),
    }


def _resolve_style(catalog, style_id=None, style_name=None):
    if style_id:
        return catalog["by_id"].get(style_id)
    if style_name:
        matches = catalog["by_name"].get(style_name.casefold(), [])
        if len(matches) == 1:
            return matches[0]
    return None


def replace_styles(input_path, output_path, old_style_ids, new_style_id):
    """替换当前内容实际套用的显式和默认样式。"""
    validate_docx(input_path)
    catalog = _read_style_catalog(input_path)
    target = catalog["by_id"].get(new_style_id)
    if not target:
        raise DocumentValidationError("目标样式不存在")

    sources = []
    missing = []
    for style_id in dict.fromkeys(old_style_ids):
        item = catalog["by_id"].get(style_id)
        if item:
            sources.append(item)
        else:
            missing.append(style_id)
    if missing:
        raise DocumentValidationError("以下源样式不存在：" + "、".join(missing))

    sources = [item for item in sources if item["id"] != target["id"]]
    if not sources:
        raise DocumentValidationError("源样式与目标样式相同")
    conflicts = [item["name"] for item in sources if item["type"] != target["type"]]
    if conflicts:
        raise DocumentValidationError(
            "样式类型不匹配：" + "、".join(conflicts) + f" 不能替换为 {target['name']}"
        )

    source_ids = {item["id"] for item in sources}
    containers = {
        tag: container for tag, container in STYLE_CONTAINERS.items()
        if container[0] == target["type"]
    }
    if not containers:
        raise DocumentValidationError("没有内容直接套用该类型的样式")
    replacements = {}
    counts = Counter()

    with zipfile.ZipFile(input_path, "r") as archive:
        for info in archive.infolist():
            if not _is_xml_part(info) or info.filename in (*STYLE_PARTS, NUMBERING_PART):
                continue
            root = _parse_xml(archive.read(info), info.filename)
            if root.tag not in STORY_ROOTS:
                continue
            modified = False
            for element in root.iter(*containers):
                container = containers[element.tag]
                if not _is_current_content(element) or _applied_style(element, catalog, container) not in source_ids:
                    continue
                _, properties, style_tag, counter_key = container
                props = element.find(properties)
                if props is None:
                    props = etree.Element(properties)
                    element.insert(0, props)
                style = props.find(style_tag)
                if style is None:
                    style = etree.Element(style_tag)
                    props.insert(0, style)
                style.set(W + "val", target["id"])
                counts[counter_key] += 1
                modified = True
            if modified:
                replacements[info.filename] = _serialize_xml(root)

    total = sum(counts.values())
    if total == 0:
        raise DocumentValidationError("未找到使用所选样式的内容")
    _rewrite_zip(input_path, output_path, replacements)
    return {
        "replaced_paragraphs": counts["paragraphs"],
        "replaced_runs": counts["runs"],
        "replaced_tables": counts["tables"],
        "replaced_other": counts["other"],
        "total_replaced": total,
    }


def _remove_result(info):
    tmp_dir = info.get("tmp_dir")
    if tmp_dir and os.path.isdir(tmp_dir):
        shutil.rmtree(tmp_dir, ignore_errors=True)


def _cleanup_old_files(force=False):
    """只清理过期结果；进程退出时 force=True 清理全部。"""
    now = time.time()
    expired = []
    with PROCESSED_FILES_LOCK:
        for file_id, info in list(PROCESSED_FILES.items()):
            if force or now - info.get("created_at", now) > RESULT_TTL_SECONDS:
                expired.append(PROCESSED_FILES.pop(file_id))
    for info in expired:
        _remove_result(info)


def _register_result(output_path, tmp_dir, original_name, suffix):
    file_id = str(uuid.uuid4())
    with PROCESSED_FILES_LOCK:
        PROCESSED_FILES[file_id] = {
            "path": output_path,
            "tmp_dir": tmp_dir,
            "original_name": original_name,
            "suffix": suffix,
            "created_at": time.time(),
        }
    return file_id


def _get_result(file_id):
    _cleanup_old_files()
    with PROCESSED_FILES_LOCK:
        info = PROCESSED_FILES.get(file_id)
        if not info or not os.path.isfile(info["path"]):
            return None
        return dict(info)


def _valid_docx_filename(filename):
    return bool(filename) and filename.lower().endswith(".docx")


def _save_upload(upload, tmp_dir):
    input_path = os.path.join(tmp_dir, "input.docx")
    upload.save(input_path)
    validate_docx(input_path)
    return input_path


def _json_error(message, status=400):
    return jsonify({"error": message}), status


def _parse_string_list(raw_value, field_label):
    try:
        value = json.loads(raw_value)
    except (TypeError, json.JSONDecodeError) as exc:
        raise DocumentValidationError(f"{field_label}格式无效") from exc
    if (
        not isinstance(value, list)
        or not value
        or not all(isinstance(item, str) and item for item in value)
    ):
        raise DocumentValidationError(f"{field_label}格式无效")
    if len(value) > 500:
        raise DocumentValidationError("一次最多选择 500 个源样式")
    return value


@app.errorhandler(RequestEntityTooLarge)
def handle_file_too_large(_error):
    limit_mb = MAX_UPLOAD_BYTES // (1024 * 1024)
    return _json_error(f"文件过大，最大支持 {limit_mb} MB", 413)


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/health")
def health():
    return jsonify({"status": "ready"})


@app.route("/process", methods=["POST"])
def process():
    upload = request.files.get("file")
    if not upload:
        return _json_error("未选择文件")
    if not _valid_docx_filename(upload.filename):
        return _json_error("仅支持 .docx 文件")

    _cleanup_old_files()
    tmp_dir = tempfile.mkdtemp(prefix="word-style-cleaner-")
    registered = False
    try:
        input_path = _save_upload(upload, tmp_dir)
        output_path = os.path.join(tmp_dir, "output.docx")
        selected = None
        if "style_ids" in request.form:
            selected = json.loads(request.form["style_ids"])
            if not isinstance(selected, list) or not all(isinstance(s, str) for s in selected):
                raise DocumentValidationError("清理列表格式无效")
        stats = clean_styles(input_path, output_path, selected)
        file_id = _register_result(
            output_path, tmp_dir, upload.filename, "_样式已清理",
        )
        registered = True
        return jsonify({"file_id": file_id, **stats})
    except json.JSONDecodeError:
        return _json_error("清理列表格式无效")
    except DocumentValidationError as exc:
        return _json_error(str(exc))
    except Exception:
        app.logger.exception("Failed to clean document")
        return _json_error("处理失败，请确认文档未损坏后重试", 500)
    finally:
        if not registered:
            shutil.rmtree(tmp_dir, ignore_errors=True)


@app.route("/preview", methods=["POST"])
def preview():
    upload = request.files.get("file")
    if not upload:
        return _json_error("未选择文件")
    if not _valid_docx_filename(upload.filename):
        return _json_error("仅支持 .docx 文件")
    mode = request.form.get("mode", "clean")
    if mode not in {"clean", "all"}:
        return _json_error("不支持的分析模式")

    tmp_dir = tempfile.mkdtemp(prefix="word-style-preview-")
    try:
        input_path = _save_upload(upload, tmp_dir)
        if mode == "all":
            return jsonify(collect_all_styles(input_path))
        return jsonify(_style_summary(analyze_styles_for_cleaning(input_path)))
    except DocumentValidationError as exc:
        return _json_error(str(exc))
    except Exception:
        app.logger.exception("Failed to preview document")
        return _json_error("分析失败，请确认文档未损坏后重试", 500)
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


@app.route("/replace", methods=["POST"])
def replace():
    upload = request.files.get("file")
    if not upload:
        return _json_error("未选择文件")
    if not _valid_docx_filename(upload.filename):
        return _json_error("仅支持 .docx 文件")

    tmp_dir = tempfile.mkdtemp(prefix="word-style-replace-")
    registered = False
    try:
        input_path = _save_upload(upload, tmp_dir)
        catalog = _read_style_catalog(input_path)

        if request.form.get("old_style_ids"):
            old_style_ids = _parse_string_list(request.form["old_style_ids"], "源样式")
        else:
            old_names = _parse_string_list(
                request.form.get("old_styles", "[]"), "源样式"
            )
            old_style_ids = []
            for name in old_names:
                item = _resolve_style(catalog, style_name=name)
                if not item:
                    raise DocumentValidationError(f"源样式不存在或名称不唯一：{name}")
                old_style_ids.append(item["id"])

        new_style_id = request.form.get("new_style_id", "").strip()
        if not new_style_id:
            new_name = request.form.get("new_style", "").strip()
            item = _resolve_style(catalog, style_name=new_name)
            if not item:
                raise DocumentValidationError("目标样式不存在或名称不唯一")
            new_style_id = item["id"]

        output_path = os.path.join(tmp_dir, "output.docx")
        stats = replace_styles(input_path, output_path, old_style_ids, new_style_id)
        file_id = _register_result(
            output_path, tmp_dir, upload.filename, "_样式已更新",
        )
        registered = True
        return jsonify({"file_id": file_id, **stats})
    except DocumentValidationError as exc:
        return _json_error(str(exc))
    except Exception:
        app.logger.exception("Failed to replace styles")
        return _json_error("替换失败，请确认文档未损坏后重试", 500)
    finally:
        if not registered:
            shutil.rmtree(tmp_dir, ignore_errors=True)


@app.route("/preview-file", methods=["POST"])
def preview_file():
    info = _get_result(request.form.get("file_id", ""))
    if not info:
        return _json_error("文件不存在或已过期", 404)
    mode = request.form.get("mode", "all")
    if mode not in {"clean", "all"}:
        return _json_error("不支持的分析模式")
    try:
        if mode == "all":
            return jsonify(collect_all_styles(info["path"]))
        return jsonify(_style_summary(analyze_styles_for_cleaning(info["path"])))
    except DocumentValidationError as exc:
        return _json_error(str(exc))
    except Exception:
        app.logger.exception("Failed to preview processed document")
        return _json_error("分析失败，请重新处理文档", 500)


@app.route("/download", methods=["GET"])
def download():
    info = _get_result(request.args.get("file_id", ""))
    if not info:
        return _json_error("文件不存在或已过期", 404)
    base = os.path.splitext(info["original_name"])[0]
    return send_file(
        info["path"],
        as_attachment=True,
        download_name=f"{base}{info['suffix']}.docx",
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        conditional=True,
    )


atexit.register(_cleanup_old_files, True)


if __name__ == "__main__":
    from werkzeug.serving import make_server

    port = int(os.environ.get("WORD_STYLE_CLEANER_PORT", "5580"))
    server = make_server("127.0.0.1", port, app, threaded=True)
    server.serve_forever()
