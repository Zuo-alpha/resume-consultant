from __future__ import annotations

import base64
import json
import os
import re
import shutil
import subprocess
import sys
import unittest
import uuid
from pathlib import Path

from docx import Document


ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT / "SKILL.md"
BUILDER = ROOT / "scripts" / "md_to_docx.py"
PREFLIGHT = ROOT / "scripts" / "preflight.py"
FIXTURE = ROOT / "tests" / "fixtures" / "minimal_resume.md"
TINY_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
)


def run_tool(script: Path, *args: object) -> subprocess.CompletedProcess[str]:
    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    return subprocess.run(
        [sys.executable, str(script), *[str(arg) for arg in args]],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env,
        cwd=str(ROOT),
        timeout=60,
    )


def parse_simple_frontmatter(text: str) -> tuple[dict[str, str], str]:
    if not text.startswith("---\n"):
        raise AssertionError("SKILL.md must start with YAML frontmatter")
    end = text.find("\n---\n", 4)
    if end < 0:
        raise AssertionError("frontmatter terminator not found")
    metadata: dict[str, str] = {}
    for line in text[4:end].splitlines():
        key, separator, value = line.partition(":")
        if not separator:
            raise AssertionError(f"unexpected frontmatter line: {line}")
        metadata[key.strip()] = value.strip()
    return metadata, text[end + len("\n---\n") :]


class SkillStructureTests(unittest.TestCase):
    def test_frontmatter_and_required_structure(self) -> None:
        meta, body = parse_simple_frontmatter(SKILL.read_text(encoding="utf-8"))
        self.assertEqual(meta.get("name"), "resume-consultant")
        self.assertRegex(meta["name"], r"^[a-z0-9]+(?:-[a-z0-9]+)*$")
        self.assertGreater(len(meta["description"]), 30)
        for token in ("简历", "模板", "招聘要求", "评审", "反馈"):
            self.assertIn(token, meta["description"])
        self.assertIn("加载后的开场：先说流程，再问第一个问题", body)
        self.assertIn("不要默认“毕业三年内、单一雇主”", body)
        self.assertNotIn("本方法默认面向", body)
        for number in range(1, 7):
            self.assertIn(f"阶段 {number}｜", body)
        for phrase in (
            "确认、修改，还是补信息",
            "另起",
            "真实资料不进 Skill",
            "不同角度检查",
            "阶段 6",
            "新的已确认素材",
            "同步更新完整资料并升到新版本",
            "内部称“双轨制”",
        ):
            self.assertIn(phrase, body)
        opening = body.split("## 加载后的开场", 1)[1].split("## 和用户说话", 1)[0]
        self.assertIn("我会分六步帮你把简历做好", opening)
        self.assertEqual(opening.count("？"), 1)
        self.assertIn("先问你第一个问题", opening)

    def test_referenced_local_resources_exist(self) -> None:
        text = SKILL.read_text(encoding="utf-8")
        expected = [
            "references/workflow-and-data.md",
            "references/jd-tailoring.md",
            "references/review-and-feedback.md",
            "references/output-and-preflight.md",
            "references/plain-language-guide.md",
            "assets/resume-template-v1.0.md",
            "assets/jd-matching-analysis-template.md",
            "assets/workspace-seed/state.example.json",
            "assets/workspace-seed/feedback-ledger.example.md",
            "assets/workspace-seed/build.example.json",
            "scripts/md_to_docx.py",
            "scripts/preflight.py",
        ]
        for relative in expected:
            self.assertTrue((ROOT / relative).is_file(), relative)
        # All path-like references to this bundle's directories must resolve.
        for match in re.finditer(r"`((?:references|assets|scripts)/[A-Za-z0-9._/-]+)`", text):
            relative = match.group(1).rstrip("/")
            self.assertTrue((ROOT / relative).exists(), relative)

    def test_seed_files_are_valid_and_unfilled(self) -> None:
        state = json.loads((ROOT / "assets" / "workspace-seed" / "state.example.json").read_text(encoding="utf-8"))
        self.assertEqual(state["current_stage"], 1)
        self.assertEqual(state["status"], "awaiting_identity")
        self.assertIsNone(state["identity"])
        self.assertIsNone(state["active_jd"])
        self.assertEqual(state["confirmations"], [])
        example = json.loads((ROOT / "assets" / "workspace-seed" / "build.example.json").read_text(encoding="utf-8"))
        self.assertIsNone(example["photo"])
        self.assertIn("<", example["author"])

    def test_no_real_contact_pattern_in_bundle(self) -> None:
        email = re.compile(r"(?i)[a-z0-9._%+-]+@[a-z0-9.-]+\.(?:com|cn|net|org)")
        mobile = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")
        allowed = {"example@example.invalid"}
        for path in ROOT.rglob("*"):
            if not path.is_file() or path.suffix.lower() not in {".md", ".py", ".json", ".txt"}:
                continue
            text = path.read_text(encoding="utf-8")
            for match in email.findall(text):
                self.assertIn(match.casefold(), allowed, str(path))
            for match in mobile.findall(text):
                self.assertEqual(match, "13800000000", str(path))

    def test_jd_matching_basis_uses_specific_items_and_blockers(self) -> None:
        jd = (ROOT / "references" / "jd-tailoring.md").read_text(encoding="utf-8")
        feedback = (ROOT / "references" / "review-and-feedback.md").read_text(encoding="utf-8")
        template = (ROOT / "assets" / "resume-template-v1.0.md").read_text(encoding="utf-8")
        analysis = (ROOT / "assets" / "jd-matching-analysis-template.md").read_text(encoding="utf-8")
        required = (
            "匹配依据：条目对证据，不对名字",
            "工作对象",
            "核心动作与交付物",
            "明示硬门槛未满足＝阻断",
            "主要工作内容整体不同＝结构性不匹配",
            "加分项和软性优势不能抵扣阻断",
            "用投递反馈校准匹配结论",
            "约面/进入下一轮",
            "一次拒信或一次约面是小样本",
        )
        for phrase in required:
            self.assertIn(phrase, jd)
        self.assertIn("匹配判断本身错了", feedback)
        self.assertIn("先按条目判匹配，再谈改写", template)
        for phrase in (
            "匹配只依据 JD 原文具体条目与已确认的本人证据",
            "是否阻断投递建议",
            "结论等级与表格一致",
            "真实反馈校准记录",
            "约面只是流程正向信号",
        ):
            self.assertIn(phrase, analysis)

    def test_plain_language_newcomer_guide(self) -> None:
        guide = (ROOT / "references" / "plain-language-guide.md").read_text(encoding="utf-8")
        self.assertIn("新手引导与日常用词指南", guide)
        self.assertIn("我会分六步帮你把简历做好", guide)
        self.assertIn("身份必须是第一个问题", guide)
        for phrase in ("确认门", "硬门槛", "核心职责", "证据映射", "多视角", "校准", "ATS（招聘系统）"):
            self.assertIn(phrase, guide)
        self.assertIn("不建议说：“硬门槛阻断", guide)
        self.assertIn("直接说结论，再给下一步", guide)


class ToolingTests(unittest.TestCase):
    def setUp(self) -> None:
        # Some sandboxed Windows runners deny access to directories created
        # with tempfile's private mode; create an ordinary inheriting directory.
        scratch = ROOT.parent / ".test-tmp"
        scratch.mkdir(exist_ok=True)
        self.dir = scratch / ("test-" + uuid.uuid4().hex[:10])
        self.dir.mkdir()

    def tearDown(self) -> None:
        shutil.rmtree(self.dir, ignore_errors=True)
        try:
            self.dir.parent.rmdir()  # only removes the now-empty shared scratch dir
        except OSError:
            pass

    def test_build_without_photo_scrubs_internal_notes_and_metadata(self) -> None:
        output = self.dir / "synthetic.docx"
        result = run_tool(
            BUILDER,
            "--input",
            FIXTURE,
            "--output",
            output,
            "--profile",
            "standard",
            "--author",
            "测试候选人",
            "--title",
            "测试标题",
            "--subject",
            "测试主题",
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        summary = json.loads(result.stdout)
        self.assertEqual(summary["tables"], 0)
        self.assertEqual(summary["images"], 0)

        doc = Document(str(output))
        text = "\n".join(p.text for p in doc.paragraphs)
        self.assertIn("示例姓名", text)
        self.assertIn("核心优势", text)
        self.assertNotIn("内部批注", text)
        self.assertIn("正文引用段", text)
        props = doc.core_properties
        self.assertEqual(props.author, "测试候选人")
        self.assertEqual(props.last_modified_by, "测试候选人")
        self.assertEqual(props.title, "测试标题")
        self.assertEqual(props.comments, "")
        self.assertNotIn("python-docx", props.comments.casefold())

        check = run_tool(PREFLIGHT, "--docx", output, "--json")
        self.assertEqual(check.returncode, 0, check.stdout + check.stderr)
        report = json.loads(check.stdout)
        self.assertTrue(report["passed"])
        self.assertIn("PDF_NOT_PROVIDED", [c["code"] for c in report["checks"] if c["status"] == "WARN"])
        codes = {c["code"] for c in report["checks"] if c["status"] == "PASS"}
        self.assertIn("STANDARD_MODULE_ORDER", codes)
        self.assertIn("GENERATOR_METADATA_SCRUBBED", codes)

    def test_photo_header_layout_and_expect_author(self) -> None:
        photo = self.dir / "tiny.png"
        photo.write_bytes(TINY_PNG)
        output = self.dir / "photo.docx"
        result = run_tool(
            BUILDER,
            "--input",
            FIXTURE,
            "--output",
            output,
            "--profile",
            "compact",
            "--author",
            "测试候选人",
            "--photo",
            photo,
            "--photo-width-cm",
            "2.55",
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        summary = json.loads(result.stdout)
        self.assertEqual(summary["tables"], 1)
        self.assertEqual(summary["images"], 1)
        doc = Document(str(output))
        self.assertEqual(len(doc.tables[0].rows), 1)
        self.assertEqual(len(doc.tables[0].columns), 2)
        self.assertIn("示例姓名", doc.tables[0].cell(0, 0).text)
        check = run_tool(
            PREFLIGHT,
            "--docx",
            output,
            "--expect-author",
            "测试候选人",
            "--json",
        )
        self.assertEqual(check.returncode, 0, check.stdout + check.stderr)
        report = json.loads(check.stdout)
        self.assertIn("PHOTO_HEADER_LAYOUT", {c["code"] for c in report["checks"] if c["status"] == "PASS"})
        self.assertIn("EXPECTED_AUTHOR", {c["code"] for c in report["checks"] if c["status"] == "PASS"})
        self.assertTrue(any(c["code"] == "MARGINS_BELOW_TEMPLATE_RECOMMENDATION" for c in report["checks"]))

    def test_builder_refuses_overwrite_without_force(self) -> None:
        output = self.dir / "exists.docx"
        args = ["--input", FIXTURE, "--output", output, "--author", "测试候选人"]
        first = run_tool(BUILDER, *args)
        self.assertEqual(first.returncode, 0, first.stderr)
        before = output.read_bytes()
        second = run_tool(BUILDER, *args)
        self.assertNotEqual(second.returncode, 0)
        self.assertIn("already exists", second.stderr)
        self.assertEqual(before, output.read_bytes())
        third = run_tool(BUILDER, *args, "--force")
        self.assertEqual(third.returncode, 0, third.stderr)

    def test_placeholder_and_internal_marker_fail_preflight(self) -> None:
        source = self.dir / "bad.md"
        source.write_text(FIXTURE.read_text(encoding="utf-8") + "\n- 【待补充】\n", encoding="utf-8")
        output = self.dir / "bad.docx"
        built = run_tool(BUILDER, "--input", source, "--output", output, "--author", "测试候选人")
        self.assertEqual(built.returncode, 0, built.stderr)
        check = run_tool(PREFLIGHT, "--docx", output, "--json")
        self.assertEqual(check.returncode, 1)
        report = json.loads(check.stdout)
        self.assertFalse(report["passed"])
        self.assertIn("DRAFT_MARKER_FOUND", [c["code"] for c in report["checks"] if c["status"] == "FAIL"])
        self.assertNotIn("待补充", check.stdout)

    def test_custom_forbidden_term_and_release_name_do_not_echo_values(self) -> None:
        output = self.dir / "test.docx"
        built = run_tool(BUILDER, "--input", FIXTURE, "--output", output, "--author", "测试候选人")
        self.assertEqual(built.returncode, 0, built.stderr)
        terms = self.dir / "terms.txt"
        secret_test_token = "只有测试知道的禁词"
        terms.write_text(secret_test_token + "\n", encoding="utf-8")
        check = run_tool(
            PREFLIGHT,
            "--docx",
            output,
            "--forbidden-terms-file",
            terms,
            "--release-name",
            "--json",
        )
        # Fixture does not contain the custom term; the clean file passes.
        self.assertEqual(check.returncode, 0, check.stdout + check.stderr)
        secret_source = self.dir / "secret.md"
        secret_source.write_text(
            FIXTURE.read_text(encoding="utf-8") + "\n- " + secret_test_token + "\n",
            encoding="utf-8",
        )
        secret_docx = self.dir / "secret.docx"
        secret_build = run_tool(BUILDER, "--input", secret_source, "--output", secret_docx, "--author", "测试候选人")
        self.assertEqual(secret_build.returncode, 0, secret_build.stderr)
        secret_check = run_tool(
            PREFLIGHT,
            "--docx",
            secret_docx,
            "--forbidden-terms-file",
            terms,
            "--json",
        )
        self.assertEqual(secret_check.returncode, 1)
        self.assertIn("EXTERNAL_FORBIDDEN_TERM_FOUND", secret_check.stdout)
        self.assertNotIn(secret_test_token, secret_check.stdout)
        self.assertNotIn(secret_test_token, secret_check.stderr)
        bad_named = self.dir / "v1.2-JD定制草稿.docx"
        bad_named.write_bytes(output.read_bytes())
        check2 = run_tool(PREFLIGHT, "--docx", bad_named, "--release-name", "--json")
        self.assertEqual(check2.returncode, 1)
        self.assertNotIn("JD定制草稿", check2.stdout)
        self.assertIn("RELEASE_FILENAME_INTERNAL", check2.stdout)

    def test_config_supplies_metadata_and_relative_photo(self) -> None:
        photo = self.dir / "avatar.png"
        photo.write_bytes(TINY_PNG)
        output = self.dir / "configured.docx"
        config = self.dir / "build.json"
        config.write_text(
            json.dumps(
                {
                    "profile": "standard",
                    "author": "测试候选人",
                    "title": "配置标题",
                    "subject": "配置主题",
                    "photo": "avatar.png",
                    "photo_width_cm": 2.3,
                },
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )
        result = run_tool(BUILDER, "--input", FIXTURE, "--output", output, "--config", config)
        self.assertEqual(result.returncode, 0, result.stderr)
        doc = Document(str(output))
        self.assertEqual(doc.core_properties.title, "配置标题")
        self.assertEqual(len(doc.tables), 1)
        self.assertEqual(len(doc.inline_shapes), 1)


if __name__ == "__main__":
    unittest.main(verbosity=2)
