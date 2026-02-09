#!/bin/bash

echo "======================================"
echo "   文件上传功能环境检查"
echo "======================================"
echo ""

# 颜色定义
GREEN='\033[0;32m'
RED='\033[0;31m'
YELLOW='\033[1;33m'
NC='\033[0m' # No Color

# 检查 Python
echo -n "检查 Python 3... "
if command -v python3 &> /dev/null; then
    PYTHON_VERSION=$(python3 --version 2>&1)
    echo -e "${GREEN}✓${NC} $PYTHON_VERSION"
else
    echo -e "${RED}✗${NC} 未安装"
    exit 1
fi

# 检查 Streamlit
echo -n "检查 Streamlit... "
if python3 -c "import streamlit" 2>/dev/null; then
    ST_VERSION=$(python3 -c "import streamlit; print(streamlit.__version__)")
    echo -e "${GREEN}✓${NC} $ST_VERSION"
else
    echo -e "${RED}✗${NC} 未安装"
    echo "  安装命令: pip3 install streamlit"
fi

# 检查 Requests
echo -n "检查 Requests... "
if python3 -c "import requests" 2>/dev/null; then
    echo -e "${GREEN}✓${NC}"
else
    echo -e "${RED}✗${NC} 未安装"
    echo "  安装命令: pip3 install requests"
fi

echo ""
echo "--- 可选依赖（用于特殊文件格式） ---"

# 检查 PyPDF2
echo -n "检查 PyPDF2 (PDF)... "
if python3 -c "import PyPDF2" 2>/dev/null; then
    echo -e "${GREEN}✓${NC}"
else
    echo -e "${YELLOW}○${NC} 未安装（可选）"
    echo "  安装命令: pip3 install PyPDF2"
fi

# 检查 python-docx
echo -n "检查 python-docx (DOCX)... "
if python3 -c "import docx" 2>/dev/null; then
    echo -e "${GREEN}✓${NC}"
else
    echo -e "${YELLOW}○${NC} 未安装（可选）"
    echo "  安装命令: pip3 install python-docx"
fi

# 检查 openpyxl
echo -n "检查 openpyxl (XLSX)... "
if python3 -c "import openpyxl" 2>/dev/null; then
    echo -e "${GREEN}✓${NC}"
else
    echo -e "${YELLOW}○${NC} 未安装（可选）"
    echo "  安装命令: pip3 install openpyxl"
fi

# 检查 python-pptx
echo -n "检查 python-pptx (PPTX)... "
if python3 -c "import pptx" 2>/dev/null; then
    echo -e "${GREEN}✓${NC}"
else
    echo -e "${YELLOW}○${NC} 未安装（可选）"
    echo "  安装命令: pip3 install python-pptx"
fi

echo ""
echo "--- Ollama 服务检查 ---"

# 检查 Ollama 服务
echo -n "检查 Ollama 服务... "
if curl -s http://localhost:11434/api/tags > /dev/null 2>&1; then
    echo -e "${GREEN}✓${NC} 运行中"

    # 检查模型
    echo -n "检查 qwen2.5:7b 模型... "
    if curl -s http://localhost:11434/api/tags | grep -q "qwen2.5:7b"; then
        echo -e "${GREEN}✓${NC} 已安装"
    else
        echo -e "${YELLOW}○${NC} 未安装"
        echo "  安装命令: ollama pull qwen2.5:7b"
    fi
else
    echo -e "${RED}✗${NC} 未运行"
    echo "  启动命令: ollama serve"
    echo "  或在后台运行: ollama serve &"
fi

echo ""
echo "--- 测试文件检查 ---"

# 检查测试文件
echo -n "检查测试文件... "
if [ -f "简单测试文件.txt" ]; then
    echo -e "${GREEN}✓${NC} 简单测试文件.txt"
else
    echo -e "${YELLOW}○${NC} 测试文件不存在，正在创建..."
    cat > 简单测试文件.txt << 'EOF'
目标用户：大学生

核心功能：
1. 学习计划管理
2. 任务提醒
3. 进度跟踪

预期效果：提升学习效率30%
EOF
    echo -e "${GREEN}✓${NC} 已创建"
fi

echo ""
echo "--- 应用文件检查 ---"

echo -n "检查 app.py... "
if [ -f "app.py" ]; then
    echo -e "${GREEN}✓${NC}"
    # 检查语法
    if python3 -m py_compile app.py 2>/dev/null; then
        echo -e "  ${GREEN}✓${NC} 语法正确"
    else
        echo -e "  ${RED}✗${NC} 语法错误"
    fi
else
    echo -e "${RED}✗${NC} 文件不存在"
    exit 1
fi

echo ""
echo "======================================"
echo "   环境检查完成"
echo "======================================"
echo ""

# 给出建议
echo "📋 下一步操作："
echo ""
echo "1. 如果所有必需依赖都已安装，运行："
echo -e "   ${GREEN}streamlit run app.py${NC}"
echo ""
echo "2. 浏览器打开后："
echo "   - 找到文件上传区域（📎 图标）"
echo "   - 上传「简单测试文件.txt」"
echo "   - 等待摘要生成"
echo "   - 输入需求并生成 PRD"
echo ""
echo "3. 详细测试步骤请查看："
echo -e "   ${YELLOW}如何测试.md${NC}"
echo ""
