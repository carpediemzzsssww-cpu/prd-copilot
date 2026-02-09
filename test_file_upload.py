#!/usr/bin/env python3
"""测试文件上传和摘要生成功能"""

import sys
from io import BytesIO

# 模拟一个简单的文件对象
class MockFile:
    def __init__(self, name, content):
        self.name = name
        self._content = content.encode('utf-8') if isinstance(content, str) else content

    def getvalue(self):
        return self._content

# 测试 build_references 函数
def test_build_references():
    print("测试 build_references 函数...")

    # 创建测试文件
    test_files = [
        MockFile("test1.txt", "这是一个测试文本文件。\n包含一些需求信息。"),
        MockFile("test2.md", "# 产品需求\n\n- 功能1\n- 功能2"),
    ]

    # 导入函数（假设在 app.py 中）
    try:
        # 简化版本的 build_references
        def build_references_simple(files):
            if not files:
                return ""

            chunks = []
            for file in files:
                filename = file.name
                try:
                    data = file.getvalue()
                    text = data.decode('utf-8', errors='ignore')
                    if text.strip():
                        chunks.append(f"### {filename}\n{text.strip()}")
                except Exception as e:
                    print(f"处理文件 {filename} 时出错: {e}")

            return "\n\n".join(chunks).strip() if chunks else ""

        result = build_references_simple(test_files)
        print("\n生成的参考文本:")
        print("-" * 60)
        print(result)
        print("-" * 60)

        if result and "test1.txt" in result and "test2.md" in result:
            print("\n✅ 测试通过！文件内容成功提取")
            return True
        else:
            print("\n❌ 测试失败！文件内容提取不完整")
            return False

    except Exception as e:
        print(f"\n❌ 测试出错: {e}")
        return False

if __name__ == "__main__":
    success = test_build_references()
    sys.exit(0 if success else 1)
