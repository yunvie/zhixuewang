import os
import unicodedata
import requests
from concurrent.futures import ThreadPoolExecutor, as_completed

try:
    from openpyxl import Workbook
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
TOKEN_FILE = os.path.join(SCRIPT_DIR, "token.txt")
URL_EXAM_LIST = "https://ali-bg.zhixue.com/api-classreport/class/classReportList/?examName&gradeCode=all&classId=all&subjectCode=all&searchType=circlesType&circlesYear=2023&examTypeCode=all&token={token}"
URL_EXAM_DETAIL = "https://ali-bg.zhixue.com/api-classreport/class/examscoreInfo/"

_exam_details_cache = {}
_grade_aggregate_cache = {}



def get_token_interactive():
    """交互式获取 Token"""
    if os.path.exists(TOKEN_FILE):
        try:
            with open(TOKEN_FILE, 'r', encoding='utf-8') as f:
                token = f.read().strip()
            if token:
                print(f"📋 检测到本地 Token: {token[:10]}...")
                choice = input("   是否使用? (Y/n): ").strip().lower()
                if choice != 'n':
                    return token
        except (IOError, OSError):
            pass

    while True:
        token = input("\n🔑 请输入 Token (eyJ开头): ").strip()
        if token:
            save = input("   是否保存到本地? (y/N): ").strip().lower()
            if save == 'y':
                with open(TOKEN_FILE, 'w', encoding='utf-8') as f:
                    f.write(token)
            return token

def resolve_subject_name(subject_code, dynamic_map: dict):
    """解析科目名称"""
    return dynamic_map.get(str(subject_code), f"未知科目({subject_code})")

def safe_float(value):
    """安全转换为浮点数"""
    try:
        return float(value)
    except (ValueError, TypeError):
        return 0.0

def display_width(text):
    """计算字符串的显示宽度（中文占2列）"""
    w = 0
    for ch in str(text):
        w += 2 if unicodedata.east_asian_width(ch) in ('F', 'W') else 1
    return w

def pad(text, width):
    """按显示宽度右填充空格"""
    text = str(text)
    return text + ' ' * max(0, width - display_width(text))

def print_table(headers, widths, rows):
    """打印对齐的表格"""
    total_w = sum(widths) + len(widths) - 1
    print('-' * total_w)
    print(' '.join(pad(h, w) for h, w in zip(headers, widths)))
    print('-' * total_w)
    for row in rows:
        print(' '.join(pad(str(c), w) for c, w in zip(row, widths)))

def export_excel(filename, headers, rows):
    """导出数据到脚本目录下的 Excel 文件"""
    fpath = os.path.join(SCRIPT_DIR, filename)
    if HAS_OPENPYXL:
        wb = Workbook()
        ws = wb.active
        ws.append(headers)
        for row in rows:
            ws.append([str(c) for c in row])
        wb.save(fpath)
    else:
        import csv
        fpath = fpath.replace('.xlsx', '.csv')
        with open(fpath, 'w', newline='', encoding='utf-8-sig') as f:
            w = csv.writer(f)
            w.writerow(headers)
            w.writerows(rows)
    return fpath


def get_exam_list(token):
    """获取考试列表并动态解析科目映射"""
    print("🌐 正在获取考试列表...")
    try:
        url = URL_EXAM_LIST.format(token=token)
        res = requests.get(url, verify=False)
        res.raise_for_status()

        try:
            data = res.json()
        except ValueError:
            print(f"❌ API 返回了非 JSON 数据: {res.text[:100]}")
            return None
        
        if data.get("errorCode") == 1:
            raw_result = data.get("result", {})
            
            exam_list_data = []
            if isinstance(raw_result, dict):
                if "classPaperSummaryList" in raw_result:
                    exam_list_data = raw_result["classPaperSummaryList"]
                elif "list" in raw_result:
                    exam_list_data = raw_result["list"]
            elif isinstance(raw_result, list):
                exam_list_data = raw_result

            if not isinstance(exam_list_data, list):
                print(f"❌ 无法识别的列表结构: {type(raw_result)}")
                return None

            processed_exams = []

            for item in exam_list_data:
                if not isinstance(item, dict): continue

                info_source = item.get("data")
                if not isinstance(info_source, dict):
                    info_source = item

                exam_info = {
                    "examId": info_source.get("examId"),
                    "examName": info_source.get("examName") or "未知考试名称",
                    "gradeName": info_source.get("gradeName") or "未知年级"
                }

                subject_map = {}
                class_list = item.get("classList") or info_source.get("classList") or []

                if isinstance(class_list, list) and class_list:
                    for cls in class_list:
                        if not isinstance(cls, dict): continue

                        if exam_info["gradeName"] == "未知年级" and "className" in cls:
                            c_name = cls["className"]
                            if c_name: exam_info["gradeName"] = c_name[:4]

                        for sub in cls.get("examSubjectList", []):
                            if isinstance(sub, dict):
                                s_code = sub.get("subjectCode")
                                s_name = sub.get("subjectName")
                                if s_code and s_name:
                                    subject_map[str(s_code)] = s_name
                
                exam_info["subject_map"] = subject_map
                processed_exams.append(exam_info)
                
            print(f"✅ 获取成功: 找到 {len(processed_exams)} 场考试")
            return processed_exams
        else:
            print(f"❌ API 业务错误: {data.get('errorInfo')}")

    except requests.RequestException as e:
        print(f"❌ 请求发生异常: {e}")
    return None

def get_exam_details(exam_id, token):
    """获取考试详情（带缓存）"""
    cache_key = f"{exam_id}_{token[:10]}"
    if cache_key in _exam_details_cache:
        return _exam_details_cache[cache_key]
    
    try:
        url = f"{URL_EXAM_DETAIL}?examId={exam_id}&token={token}"
        res = requests.get(url, verify=False)
        data = res.json()
        if data.get("errorCode") == 1:
            _exam_details_cache[cache_key] = data
            return data
    except Exception as e:
        print(f"❌ 获取详情失败: {e}")
    return None

def get_class_student_scores(exam_id, class_id, token):
    """获取单班成绩"""
    try:
        url = f"{URL_EXAM_DETAIL}?classId={class_id}&examId={exam_id}&orderField=score&token={token}"
        res = requests.get(url, verify=False)
        return res.json()
    except (requests.RequestException, ValueError):
        return None



def extract_classes_from_details(exam_details):
    """从详情中提取班级列表"""
    if not exam_details: return None
    result = exam_details.get("result", {})
    
    class_info = {}
    for item in result.get("allClass", []):
        if cid := item.get("classId"):
            class_info[cid] = {'name': item.get("className", "未知"), 'count': 0}

    students = result.get("studentScoreDetailDTO", [])
    if isinstance(students, list):
        for s in students:
            cid = s.get("classId")
            if cid:
                if cid not in class_info:
                    class_info[cid] = {'name': s.get("className", "未知"), 'count': 0}
                class_info[cid]['count'] += 1

    return {'ids': list(class_info.keys()), 'details': class_info}

def get_grade_aggregated_data(exam_id, token, subject_map_hint=None):
    """获取全年级聚合数据，支持多班级混合科目，自动计算班级排名"""
    cache_key = f"agg_{exam_id}"
    if cache_key in _grade_aggregate_cache:
        return _grade_aggregate_cache[cache_key]

    print(f"📥 正在聚合全年级数据 (ExamID: {exam_id})...")
    details = get_exam_details(exam_id, token)
    if not details: return None

    classes = extract_classes_from_details(details)
    if not classes or not classes['ids']:
        return None

    merged_subject_map = subject_map_hint.copy() if subject_map_hint else {}

    detail_subjects = details.get("result", {}).get("allSubjectList", [])
    if isinstance(detail_subjects, list):
        for sub in detail_subjects:
            if code := sub.get("subjectCode"):
                merged_subject_map[str(code)] = sub.get("subjectName")

    all_students = []
    
    def fetch_class(cid):
        data = get_class_student_scores(exam_id, cid, token)
        if data and data.get("errorCode") == 1:
            result = data.get("result", {})
            return cid, result.get("studentScoreDetailDTO", []), result.get("allSubjectList", [])
        return cid, [], []

    with ThreadPoolExecutor(max_workers=8) as executor:
        futures = {executor.submit(fetch_class, cid): cid for cid in classes['ids']}
        for f in as_completed(futures):
            cid, students, cls_subjects = f.result()

            if isinstance(cls_subjects, list):
                for sub in cls_subjects:
                    if code := sub.get("subjectCode"):
                        merged_subject_map[str(code)] = sub.get("subjectName")

            c_name = classes['details'][cid]['name']
            if isinstance(students, list):
                for s in students:
                    if s.get("allScore") == "未扫，不计排名": continue
                    s = dict(s)
                    s['classId'] = cid
                    s['className'] = c_name
                    s['totalScore'] = safe_float(s.get('allScore'))
                    all_students.append(s)

    all_students.sort(key=lambda x: x['totalScore'], reverse=True)
    grade_ranks = {s['userName']: i+1 for i, s in enumerate(all_students)}

    class_buckets = {}
    for s in all_students:
        cid = s['classId']
        if cid not in class_buckets: class_buckets[cid] = []
        class_buckets[cid].append(s)

    for cid, students in class_buckets.items():
        students.sort(key=lambda x: x['totalScore'], reverse=True)
        for i, s in enumerate(students, 1):
            s['classRank'] = i

    all_students.sort(key=lambda x: x['totalScore'], reverse=True)

    data = {
        'students': all_students,
        'exam_info': details.get('result', {}).get('examInfo', {}),
        'subject_map': merged_subject_map,
        'detail_subjects': detail_subjects,
        'grade_ranks': grade_ranks
    }
    _grade_aggregate_cache[cache_key] = data
    return data





def select_exam(exams):
    """选择考试"""
    print("\n📋 考试列表：")
    headers = ["序号", "考试名称", "年级"]
    widths = [6, 36, 12]
    rows = []
    for i, e in enumerate(exams):
        rows.append([i + 1, e.get('examName') or '未知考试', e.get('gradeName') or '未知年级'])
    print_table(headers, widths, rows)

    while True:
        choice = input("\n请选择考试序号 (q退出): ").strip()
        if choice.lower() == 'q': return None
        try:
            idx = int(choice) - 1
            if 0 <= idx < len(exams):
                return exams[idx]
        except (ValueError, IndexError):
            pass

def feature_class_scores(exam_info, token):
    """按班级查分"""
    exam_id = exam_info['examId']
    exam_name = exam_info['examName']
    subject_map = exam_info['subject_map']

    details = get_exam_details(exam_id, token)
    classes = extract_classes_from_details(details)
    
    if not classes:
        print("❌ 未找到班级信息")
        return

    print(f"\n🏫 考试 [{exam_name}] 包含以下班级:")
    c_list = sorted(classes['details'].items(), key=lambda x: x[0])
    for i, (cid, info) in enumerate(c_list, 1):
        print(f"{i}. {info['name']} (ID: {cid})")
    
    sel = input("请选择班级序号: ").strip()
    try:
        cid = c_list[int(sel)-1][0]
    except (ValueError, IndexError):
        return

    data = get_class_student_scores(exam_id, cid, token)
    if not data or data.get("errorCode") != 1:
        print("❌ 获取失败")
        return

    students = data.get("result", {}).get("studentScoreDetailDTO", [])
    valid_s = [s for s in students if s.get("allScore") != "未扫，不计排名"]
    valid_s.sort(key=lambda x: safe_float(x.get("allScore")), reverse=True)
    
    print(f"\n📊 {classes['details'][cid]['name']} 成绩单")

    all_sub_codes = []
    for s in valid_s:
        for info in s.get('scoreInfos', []):
            code = str(info['subjectCode'])
            if code not in all_sub_codes:
                all_sub_codes.append(code)

    headers = ["排名", "姓名", "总分"]
    widths = [6, 10, 8]
    for code in all_sub_codes:
        headers.append(resolve_subject_name(code, subject_map))
        widths.append(8)

    rows = []
    for i, s in enumerate(valid_s, 1):
        row = [i, s.get('userName', ''), f"{safe_float(s.get('allScore')):.1f}"]
        score_map = {str(info['subjectCode']): info.get('score', '-') for info in s.get('scoreInfos', [])}
        for code in all_sub_codes:
            val = score_map.get(code, '-')
            try:
                val = f"{float(val):.1f}"
            except (ValueError, TypeError): pass
            row.append(val)
        rows.append(row)

    print_table(headers, widths, rows)

def feature_grade_rank(exam_info, token):
    """全年级排名（含班级排名+单科+导出）"""
    exam_id = exam_info['examId']
    exam_name = exam_info['examName']
    agg = get_grade_aggregated_data(exam_id, token, exam_info['subject_map'])
    if not agg: return
    
    students = agg['students']
    final_sub_map = agg['subject_map']
    
    ordered_subjects = agg['detail_subjects']
    sub_codes = []
    if ordered_subjects:
        sub_codes = [str(s['subjectCode']) for s in ordered_subjects]
    
    for code in final_sub_map.keys():
        if str(code) not in sub_codes:
            sub_codes.append(str(code))
    
    if not sub_codes:
        sub_codes = list(final_sub_map.keys())

    print(f"\n🏆 [{exam_name}] 全年级排名 (共 {len(students)} 人)")

    headers = ["年级排名", "班级排名", "姓名", "班级", "总分"]
    widths = [8, 8, 10, 16, 8]

    display_codes = []
    for code in sub_codes:
        s_name = resolve_subject_name(code, final_sub_map)
        if s_name:
            headers.append(s_name)
            widths.append(8)
            display_codes.append(code)

    rows_data = []
    for i, s in enumerate(students, 1):
        row = [
            i,
            s.get('classRank', '-'),
            s.get('userName', ''),
            s.get('className', ''),
            f"{s.get('totalScore', 0):.1f}"
        ]
        s_score_map = {str(info['subjectCode']): info.get('score', '-') for info in s.get('scoreInfos', [])}
        for code in display_codes:
            val = s_score_map.get(str(code), '-')
            try:
                if val not in ['-', '未扫', '未扫，不计排名']:
                    val = f"{float(val):.1f}"
            except (ValueError, TypeError): pass
            row.append(val)
        rows_data.append(row)

    print_table(headers, widths, rows_data)

    if input("\n💾 是否导出全年级排名(含单科)到Excel? (y/N): ").strip().lower() == 'y':
        safe_name = "".join([c for c in exam_name if c.isalnum() or c in (' ', '-', '_')]).strip()
        try:
            fpath = export_excel(f"{safe_name}_全校排名.xlsx", headers, rows_data)
            print(f"✅ 已导出至: {fpath}")
        except Exception as e:
            print(f"❌ 导出失败: {e}")

def feature_subject_analysis(exam_info, token):
    """单科分析"""
    exam_id = exam_info['examId']
    agg = get_grade_aggregated_data(exam_id, token, exam_info['subject_map'])
    if not agg: return

    subject_map = agg['subject_map']
    sub_list = [{"code": k, "name": v} for k, v in subject_map.items()]
    
    print("\n📚 科目列表:")
    for i, s in enumerate(sub_list, 1):
        print(f"{i}. {s['name']}")
    
    try:
        idx = int(input("选择科目: ")) - 1
        target_sub = sub_list[idx]
    except (ValueError, IndexError): return

    scode = target_sub['code']
    sname = target_sub['name']
    
    sub_scores = []
    for s in agg['students']:
        score = 0
        found = False
        for info in s.get('scoreInfos', []):
            if str(info['subjectCode']) == str(scode):
                try:
                    score = float(info['score'])
                    found = True
                except (ValueError, TypeError): pass
                break
        if found:
            sub_scores.append({'name': s['userName'], 'class': s['className'], 'score': score, 'total': s['totalScore']})
            
    sub_scores.sort(key=lambda x: x['score'], reverse=True)
    
    print(f"\n📊 [{exam_info['examName']}] - {sname} 排名")
    headers = ["排名", "姓名", "班级", "科目分", "总分"]
    widths = [6, 10, 16, 8, 8]
    table_rows = [[i, r['name'], r['class'], f"{r['score']:.1f}", f"{r['total']:.1f}"] for i, r in enumerate(sub_scores[:100], 1)]
    print_table(headers, widths, table_rows)

    if input("\n导出Excel? (y/N): ").lower() == 'y':
        export_rows = [[i, r['name'], r['class'], f"{r['score']:.1f}", f"{r['total']:.1f}"] for i, r in enumerate(sub_scores, 1)]
        try:
            fpath = export_excel(f"{sname}_排名.xlsx", headers, export_rows)
            print(f"✅ 已导出至 {fpath}")
        except Exception as e:
            print(f"❌ 导出失败: {e}")

def feature_student_report(exam_info, token):
    """个人详细报告"""
    exam_id = exam_info['examId']
    name = input("请输入学生姓名: ").strip()
    agg = get_grade_aggregated_data(exam_id, token, exam_info['subject_map'])
    if not agg: return

    targets = [s for s in agg['students'] if s['userName'] == name]
    if not targets:
        print("❌ 未找到学生")
        return
    
    student = targets[0]
    subject_map = agg['subject_map']

    c_rank = student.get('classRank', '?')
    g_rank = agg['grade_ranks'].get(name, '?')

    print(f"\n👤 成绩报告: {name} | {student['className']}")
    print(f"🏆 总分: {student['totalScore']} | 年级第 {g_rank} 名 | 班级第 {c_rank} 名")

    full_score_map = {}
    for sub in agg.get('detail_subjects', []):
        full_score_map[str(sub.get('subjectCode'))] = sub.get('standScore', sub.get('fullScore', '?'))

    headers = ["科目", "得分", "满分"]
    widths = [12, 8, 8]
    rows = []
    for info in student.get("scoreInfos", []):
        scode = str(info.get("subjectCode"))
        rows.append([
            resolve_subject_name(scode, subject_map),
            info.get("score", "0"),
            full_score_map.get(scode, "?")
        ])
    print_table(headers, widths, rows)

def feature_student_search(exams, token):
    """跨考试搜索"""
    name = input("\n🔍 输入学生姓名: ").strip()
    if not name: return

    print(f"⏳ 正在所有考试中搜索 '{name}'...")
    headers = ["考试名称", "班级", "总分", "年级排名", "班级排名"]
    widths = [30, 16, 8, 8, 8]
    rows = []
    for ex in exams:
        agg = get_grade_aggregated_data(ex.get('examId'), token, ex.get('subject_map'))
        if not agg: continue
        for t in [s for s in agg['students'] if s['userName'] == name]:
            rows.append([
                (ex.get('examName') or '')[:28],
                t['className'],
                f"{t['totalScore']:.1f}",
                agg['grade_ranks'].get(name, '-'),
                t.get('classRank', '-')
            ])
    print_table(headers, widths, rows)


def main():
    print("🎓 智学网查分工具")
    requests.packages.urllib3.disable_warnings()
    
    token = get_token_interactive()
    exams = get_exam_list(token)
    
    if not exams:
        print("❌ 无法获取考试数据，可能是Token失效或网络结构异常。")
        if input("是否删除本地Token缓存? (y/N): ").lower() == 'y':
            if os.path.exists(TOKEN_FILE): os.remove(TOKEN_FILE)
        return

    while True:
        print("\n" + "="*50)
        print("功能菜单:")
        print("1. 查看某次考试")
        print("2. 搜索学生 (跨考试)")
        print("q. 退出")
        
        choice = input("请选择: ").strip().lower()
        
        if choice == 'q':
            break
        elif choice == '2':
            feature_student_search(exams, token)
        elif choice == '1':
            exam_info = select_exam(exams)
            if not exam_info: continue
            
            while True:
                print(f"\n--- 考试: {exam_info['examName']} ---")
                print("a. 按班级查分")
                print("b. 全年级排名 (含班级排名+单科+导出)")
                print("c. 单科排名分析")
                print("d. 个人详细报告")
                print("x. 返回上一级")
                
                sub_c = input("选择功能: ").strip().lower()
                if sub_c == 'x': break
                elif sub_c == 'a': feature_class_scores(exam_info, token)
                elif sub_c == 'b': feature_grade_rank(exam_info, token)
                elif sub_c == 'c': feature_subject_analysis(exam_info, token)
                elif sub_c == 'd': feature_student_report(exam_info, token)

if __name__ == "__main__":
    main()