# Excel 函数学习笔记

> 📅 学习日期：2025-11-06
> 📚 学习内容：Excel 常用函数详解

---

## 📑 目录

1. [AVERAGE & AVERAGEIFS 函数](#1-average--averageifs-函数)
2. [VLOOKUP 函数](#2-vlookup-函数)
3. [Excel 常见错误类型](#3-excel-常见错误类型)
4. [WRAPCOLS 函数](#4-wrapcols-函数)
5. [TOCOL/TOROW vs VSTACK/HSTACK](#5-tocoltorow-vs-vstackhstack)
6. [REGEX 系列函数](#6-regex-系列函数)
7. [正则表达式基础](#7-正则表达式基础)

---

## 1. AVERAGE & AVERAGEIFS 函数

### AVERAGE - 计算平均值

**语法：**
```excel
AVERAGE(number1, [number2], ...)
```

**特点：**
- 自动忽略空单元格、文本、逻辑值和错误值
- 只计算包含数字的单元格

**示例：**
```excel
=AVERAGE(A1:A5)           // 计算 A1 到 A5 的平均值
=AVERAGE(10, 20, 30)      // 结果为 20
=AVERAGE(A1:A10, C1:C10)  // 计算两个区域的平均值
```

### AVERAGEIFS - 带条件的平均值

**语法：**
```excel
AVERAGEIFS(average_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)
```

**参数：**
- `average_range` - 要计算平均值的实际单元格区域
- `criteria_range1` - 第一个条件区域
- `criteria1` - 第一个条件

**示例：**
```excel
// 计算销售额 > 1000 的平均值
=AVERAGEIFS(B2:B10, B2:B10, ">1000")

// 计算特定产品且销售额 > 500 的平均值
=AVERAGEIFS(C2:C10, A2:A10, "苹果", C2:C10, ">500")
```

---

## 2. VLOOKUP 函数

### 功能
在表格的第一列中垂直查找指定值，返回同一行中指定列的值

### 语法
```excel
VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])
```

### 参数说明
- `lookup_value` - 要查找的值（必须在表格第一列）
- `table_array` - 要搜索的数据表格区域
- `col_index_num` - 要返回值的列号（从1开始）
- `range_lookup` - FALSE=精确匹配，TRUE=近似匹配

### 示例
```excel
// 查找员工 1002 的姓名（假设 A 列是 ID，B 列是姓名）
=VLOOKUP(1002, A2:D5, 2, FALSE)

// 查找员工 1003 的部门（C 列）
=VLOOKUP(1003, A2:D5, 3, FALSE)

// 使用绝对引用便于复制公式
=VLOOKUP(F2, $A$2:$D$5, 2, FALSE)
```

### 错误处理
```excel
// 使用 IFERROR 处理找不到的情况
=IFERROR(VLOOKUP(1005, A2:D5, 2, FALSE), "未找到")
```

### 限制与替代
- ❌ 只能从左到右查找
- ✅ 使用 XLOOKUP（Excel 2021+）更强大
- ✅ 使用 INDEX + MATCH 可从右向左查找

---

## 3. Excel 常见错误类型

### #DIV/0! - 除数为零
**原因：** 除以 0 或空单元格

**解决：**
```excel
=IFERROR(A1/B1, 0)
=IF(B1<>0, A1/B1, "")
```

### #N/A - 值不可用
**原因：** VLOOKUP、MATCH 等查找函数找不到匹配值

**解决：**
```excel
=IFERROR(VLOOKUP(A1, B1:C10, 2, FALSE), "未找到")
=IFNA(VLOOKUP(A1, B1:C10, 2, FALSE), "未找到")
```

### #VALUE! - 值类型错误
**原因：** 数学运算中使用了文本、参数类型错误

**解决：**
```excel
=VALUE(A1)+B1  // 转换文本为数字
=IFERROR(A1+B1, "计算错误")
```

### #REF! - 无效引用
**原因：** 引用的单元格被删除、列索引超出范围

**解决：**
```excel
// 使用绝对引用
=$A$1+$B$1

// 检查 VLOOKUP 列号是否在范围内
=VLOOKUP(A1, B1:D10, 3, FALSE)  // 确保列号 ≤ 3
```

### #NAME? - 名称无法识别
**原因：** 函数名拼写错误、文本没加引号

**解决：**
```excel
=SUM(A1:A10)  // 检查拼写
=IF(A1="文本", "是", "否")  // 文本加引号
```

### #NUM! - 数值错误
**原因：** 数值超出范围、参数无效（如负数开平方）

**解决：**
```excel
=IF(A1>=0, SQRT(A1), "无效输入")
=IFERROR(SQRT(A1), 0)
```

### #NULL! - 空值错误
**原因：** 两个不相交区域尝试求交集、缺少逗号

**解决：**
```excel
=SUM(A1:A5, C1:C5)  // 添加逗号分隔
```

### ##### - 列宽不足
**原因：** 列太窄显示不下、日期为负数

**解决：**
- 双击列边界自动调整宽度
- 检查日期计算是否为负

---

## 4. WRAPCOLS 函数

### 功能
将一维数组按指定列数包装成二维数组（按列包装）

### 语法
```excel
WRAPCOLS(vector, wrap_count, [pad_with])
```

### 参数
- `vector` - 要包装的一维数组
- `wrap_count` - 每列的元素数（决定有多少行）
- `pad_with` - 不足时的填充值（默认 #N/A）

### 示例
```excel
// 假设 A1:A6 = 1,2,3,4,5,6
=WRAPCOLS(A1:A6, 2)
// 结果（3列2行）：
// 1  3  5
// 2  4  6

// 使用填充值
=WRAPCOLS(A1:A5, 2, 0)
// 结果：
// 1  3  5
// 2  4  0

// 将横向数据转为多列
=WRAPCOLS(A1:F1, 3)
// 6个元素，每列3个，共2列
```

### 实际应用
```excel
// 将长列表转为4列显示
=WRAPCOLS(A1:A20, 5, "")

// 配合 SEQUENCE 创建数据
=WRAPCOLS(SEQUENCE(12), 3)
// 结果：1-12的数字，3行4列排列
```

---

## 5. TOCOL/TOROW vs VSTACK/HSTACK

### 核心区别

| 特性 | TOCOL/TOROW | VSTACK/HSTACK |
|------|-------------|---------------|
| 主要功能 | 转换为一维数组 | 合并多个数组 |
| 输入 | 单个数组 | 多个数组 |
| 输出 | 单列或单行 | 多行多列 |
| 维度变化 | 降维（2D→1D） | 拼接/堆叠 |

### TOCOL - 转为列

**语法：**
```excel
TOCOL(array, [ignore], [scan_by_column])
```

**示例：**
```excel
// 数据：A1:C2 = 1 2 3 / 4 5 6
=TOCOL(A1:C2)
// 结果（按行）：1, 2, 3, 4, 5, 6

=TOCOL(A1:C2, 0, TRUE)
// 结果（按列）：1, 4, 2, 5, 3, 6

// 忽略空白
=TOCOL(A1:C3, 1)  // ignore=1
```

### TOROW - 转为行

**语法：**
```excel
TOROW(array, [ignore], [scan_by_column])
```

**示例：**
```excel
=TOROW(A1:C2)
// 结果：1  2  3  4  5  6（横向）
```

### VSTACK - 垂直堆叠

**语法：**
```excel
VSTACK(array1, [array2], ...)
```

**示例：**
```excel
// 合并多个表格
=VSTACK(A1:B2, C1:D2)
// 结果：
// A1  B1
// A2  B2
// C1  D1
// C2  D2

// 添加表头
=VSTACK({"姓名","年龄"}, A2:B100)
```

### HSTACK - 水平堆叠

**语法：**
```excel
HSTACK(array1, [array2], ...)
```

**示例：**
```excel
// 横向合并数据
=HSTACK(A1:A3, B1:B3)
// 结果：
// A1  B1
// A2  B2
// A3  B3

// 添加计算列
=HSTACK(A1:C10, D1:D10*1.1)
```

### 使用场景对比

**TOCOL/TOROW：**
- ✅ 将表格转为一列/一行
- ✅ 忽略空白或错误值
- ✅ 对整个表格做统计

**VSTACK/HSTACK：**
- ✅ 合并多个表格
- ✅ 添加表头或总计行
- ✅ 在表格旁边添加新列

---

## 6. REGEX 系列函数

> ⚠️ 版本要求：Microsoft 365 / Excel 2024+

### REGEXTEST - 测试是否匹配

**语法：**
```excel
REGEXTEST(text, pattern, [mode])
```

**示例：**
```excel
// 检查是否包含数字
=REGEXTEST("abc123", "\d")  // TRUE

// 验证邮箱
=REGEXTEST("user@example.com", "^[\w\.-]+@[\w\.-]+\.\w+$")  // TRUE

// 验证手机号
=REGEXTEST("13812345678", "^1[3-9]\d{9}$")  // TRUE

// 不区分大小写
=REGEXTEST("Hello", "hello", "i")  // TRUE
```

### REGEXEXTRACT - 提取匹配内容

**语法：**
```excel
REGEXEXTRACT(text, pattern, [mode], [occurrence])
```

**参数：**
- `occurrence` - 1=第一个，0=全部，-1=最后一个

**示例：**
```excel
// 提取数字
=REGEXEXTRACT("订单号：12345", "\d+")  // 12345

// 提取邮箱
=REGEXEXTRACT("联系：user@example.com", "[\w\.-]+@[\w\.-]+\.\w+")

// 提取所有数字（返回数组）
=REGEXEXTRACT("苹果5个，香蕉3个", "\d+", , 0)  // {5; 3}

// 配合计算
=SUM(REGEXEXTRACT("5个+3个+8个", "\d+", , 0))  // 16

// 提取第二个匹配项
=REGEXEXTRACT("电话：138-1234-5678，备用：139-8765-4321", "\d{3}-\d{4}-\d{4}", , 2)
// 结果：139-8765-4321
```

### REGEXREPLACE - 替换匹配内容

**语法：**
```excel
REGEXREPLACE(text, pattern, replacement, [mode], [occurrence])
```

**示例：**
```excel
// 删除所有数字
=REGEXREPLACE("abc123def456", "\d", "")  // abcdef

// 手机号脱敏 ⭐
=REGEXREPLACE("13812345678", "(\d{3})\d{4}(\d{4})", "$1****$2")
// 结果：138****5678

// 身份证脱敏
=REGEXREPLACE("110101199001011234", "(\d{6})\d{8}(\d{4})", "$1********$2")
// 结果：110101********1234

// 统一日期格式
=REGEXREPLACE("2024/11/06", "/", "-")  // 2024-11-06

// 删除多余空格
=REGEXREPLACE("这是   一个    测试", " +", " ")

// 格式化电话
=REGEXREPLACE("13812345678", "(\d{3})(\d{4})(\d{4})", "$1-$2-$3")
// 结果：138-1234-5678

// 只替换第一个
=REGEXREPLACE("apple, apple, apple", "apple", "orange", , 1)
// 结果：orange, apple, apple
```

---

## 7. 正则表达式基础

### 基础字符

| 符号 | 含义 | 示例 |
|------|------|------|
| `\d` | 数字 0-9 | `\d+` 匹配 123 |
| `\D` | 非数字 | `\D+` 匹配 abc |
| `\w` | 字母数字下划线 | `\w+` 匹配 abc_123 |
| `\s` | 空白字符 | `\s+` 匹配空格 |
| `.` | 任意字符 | `a.c` 匹配 abc, a1c |
| `^` | 开头 | `^\d` 以数字开头 |
| `$` | 结尾 | `\d$` 以数字结尾 |

### 量词

| 符号 | 含义 | 示例 |
|------|------|------|
| `+` | 1次或多次 | `\d+` 匹配 1, 123 |
| `*` | 0次或多次 | `\d*` 匹配 "", 123 |
| `?` | 0次或1次 | `\d?` 匹配 "", 1 |
| `{n}` | 恰好n次 | `\d{3}` 匹配 123 |
| `{n,}` | 至少n次 | `\d{3,}` 匹配 123, 1234... |
| `{n,m}` | n到m次 | `\d{3,5}` 匹配 123-12345 |

### 字符类

| 符号 | 含义 | 示例 |
|------|------|------|
| `[abc]` | a或b或c | `[aeiou]` 匹配元音 |
| `[^abc]` | 非a、b、c | `[^0-9]` 非数字 |
| `[a-z]` | a到z范围 | `[a-zA-Z]` 所有字母 |
| `[0-9]` | 0到9 | 等同于 `\d` |

### 特殊：字符类中的点号

**重点：** `[0-9.]` 表示匹配数字或点号

```excel
// [0-9.] 在字符类中，点号失去特殊含义
=REGEXEXTRACT("价格123.45元", "[0-9.]+")  // 123.45

// 等价于 [\d.]
=REGEXEXTRACT("IP: 192.168.1.1", "[\d.]+")  // 192.168.1.1
```

**注意：** 这种写法不够严格，可能匹配 `...123...` 这样的内容

**更严格的小数匹配：**
```excel
\d+\.?\d*     // 整数或小数
\d+\.\d+      // 必须有小数部分
```

### 分组与引用

| 用法 | 说明 | 示例 |
|------|------|------|
| `(abc)` | 捕获组 | `(\d{3})-(\d{4})` |
| `$1, $2` | 替换时引用 | `$1****$2` |
| `\|` | 或 | `cat\|dog` |

---

## 📚 常用模式速查

### 数据验证

```excel
// 邮箱
=REGEXTEST(A1, "^[\w\.-]+@[\w\.-]+\.\w{2,}$")

// 手机号（中国）
=REGEXTEST(A1, "^1[3-9]\d{9}$")

// 身份证（18位）
=REGEXTEST(A1, "^\d{17}[\dXx]$")

// 日期 YYYY-MM-DD
=REGEXTEST(A1, "^\d{4}-\d{2}-\d{2}$")
```

### 数据提取

```excel
// 提取所有数字
=REGEXEXTRACT(A1, "\d+", , 0)

// 提取所有邮箱
=REGEXEXTRACT(A1, "[\w\.-]+@[\w\.-]+\.\w+", , 0)

// 提取括号内容
=REGEXEXTRACT(A1, "\(([^)]+)\)")
```

### 数据清理

```excel
// 删除所有空格
=REGEXREPLACE(A1, "\s+", "")

// 只保留字母数字
=REGEXREPLACE(A1, "[^\w]", "")

// 统一多个空格为一个
=REGEXREPLACE(A1, " +", " ")
```

### 数据脱敏

```excel
// 手机号：138****5678
=REGEXREPLACE(A1, "(\d{3})\d{4}(\d{4})", "$1****$2")

// 身份证：110101********1234
=REGEXREPLACE(A1, "(\d{6})\d{8}(\d{4})", "$1********$2")

// 邮箱：us****@example.com
=REGEXREPLACE(A1, "(.{2})[^@]+(@.+)", "$1****$2")
```

---

## 🎯 学习要点总结

### 基础函数
1. **AVERAGE** - 简单平均值
2. **AVERAGEIFS** - 多条件平均值
3. **VLOOKUP** - 查找函数（注意局限性）

### 错误处理
- 掌握 8 种常见错误类型
- 善用 IFERROR、IFNA 处理错误

### 数组函数（Microsoft 365）
- **WRAPCOLS/WRAPROWS** - 包装数组
- **TOCOL/TOROW** - 转换维度
- **VSTACK/HSTACK** - 堆叠数组

### 正则表达式（最新功能）
- **REGEXTEST** - 验证格式
- **REGEXEXTRACT** - 提取信息
- **REGEXREPLACE** - 批量替换/脱敏

---

## 📖 扩展资源

- [Excel REGEX 函数完整教程.html](./REGEX函数完整教程.html) - 精美的 HTML 教程文档
- Microsoft 官方文档：https://support.microsoft.com/excel
- 正则表达式测试工具：https://regex101.com/

---

> 💡 **学习建议：**
> - 从简单函数开始，逐步掌握高级功能
> - 多练习实际案例
> - 善用 IFERROR 处理错误
> - REGEX 函数是未来趋势，值得深入学习

**学习完成日期：** 2025-11-06
**下次复习日期：** _____________
