// CSV/Excel 批处理助手
// 免环境双击运行工具：多CSV合并去重、CSV编码互转(GBK<->UTF-8)、
// Excel多Sheet合并、Excel按列拆分。
// 源码随包公开，可自行审计与重新编译。许可证见 LICENSE。
package main

import (
	"archive/zip"
	"bufio"
	"bytes"
	"encoding/csv"
	"encoding/xml"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"sort"
	"strconv"
	"strings"
	"time"
	"unicode/utf8"

	"golang.org/x/text/encoding/simplifiedchinese"
	"golang.org/x/text/transform"
)

var logLines []string

func logf(format string, args ...interface{}) {
	s := fmt.Sprintf(format, args...)
	fmt.Println(s)
	logLines = append(logLines, time.Now().Format("15:04:05")+" "+s)
}

func saveLog(dir string) {
	if dir == "" {
		return
	}
	_ = os.MkdirAll(dir, 0755)
	_ = os.WriteFile(filepath.Join(dir, "处理日志.txt"),
		[]byte(strings.Join(logLines, "\n")+"\n"), 0644)
}

func outDir(base string) string {
	d := filepath.Join(base, "输出结果_"+time.Now().Format("20060102_150405"))
	_ = os.MkdirAll(d, 0755)
	return d
}

// ---------- 编码 ----------
func decodeGBK(b []byte) (string, error) {
	r := transform.NewReader(bytes.NewReader(b), simplifiedchinese.GBK.NewDecoder())
	out, err := io.ReadAll(r)
	return string(out), err
}

func encodeGBK(s string) ([]byte, error) {
	r := transform.NewReader(strings.NewReader(s), simplifiedchinese.GBK.NewEncoder())
	return io.ReadAll(r)
}

// readTextFile 自动识别 UTF-8 / GBK 并返回 UTF-8 文本
func readTextFile(path string) (string, string, error) {
	b, err := os.ReadFile(path)
	if err != nil {
		return "", "", err
	}
	b = bytes.TrimPrefix(b, []byte{0xEF, 0xBB, 0xBF})
	if utf8.Valid(b) {
		return string(b), "UTF-8", nil
	}
	s, err := decodeGBK(b)
	return s, "GBK", err
}

func readCSV(path string) ([][]string, string, error) {
	text, enc, err := readTextFile(path)
	if err != nil {
		return nil, enc, err
	}
	r := csv.NewReader(strings.NewReader(text))
	r.FieldsPerRecord = -1
	r.LazyQuotes = true
	r.TrimLeadingSpace = true
	rows, err := r.ReadAll()
	return rows, enc, err
}

func writeCSV(path string, rows [][]string) error {
	var buf bytes.Buffer
	buf.Write([]byte{0xEF, 0xBB, 0xBF}) // UTF-8 BOM，Excel 直接打开不乱码
	w := csv.NewWriter(&buf)
	if err := w.WriteAll(rows); err != nil {
		return err
	}
	w.Flush()
	return os.WriteFile(path, buf.Bytes(), 0644)
}

func collectFiles(input, ext string) ([]string, error) {
	info, err := os.Stat(input)
	if err != nil {
		return nil, err
	}
	if !info.IsDir() {
		return []string{input}, nil
	}
	var files []string
	entries, err := os.ReadDir(input)
	if err != nil {
		return nil, err
	}
	for _, e := range entries {
		if !e.IsDir() && strings.EqualFold(filepath.Ext(e.Name()), ext) {
			files = append(files, filepath.Join(input, e.Name()))
		}
	}
	sort.Strings(files)
	return files, nil
}

// ---------- 功能1：多CSV合并+去重 ----------
func mergeCSV(input string) (string, error) {
	files, err := collectFiles(input, ".csv")
	if err != nil {
		return "", err
	}
	if len(files) == 0 {
		return "", fmt.Errorf("没找到 CSV 文件：%s", input)
	}
	var header []string
	seen := map[string]bool{}
	var merged [][]string
	total, dup := 0, 0
	for _, f := range files {
		rows, enc, err := readCSV(f)
		if err != nil {
			logf("跳过 %s（读取失败：%v）", filepath.Base(f), err)
			continue
		}
		logf("读取 %s（%s，%d 行）", filepath.Base(f), enc, len(rows))
		for i, row := range rows {
			if i == 0 {
				if header == nil {
					header = row
					merged = append(merged, row)
				}
				continue // 其余文件的表头跳过
			}
			if len(row) == 0 || (len(row) == 1 && strings.TrimSpace(row[0]) == "") {
				continue
			}
			total++
			key := strings.Join(row, "\x00")
			if seen[key] {
				dup++
				continue
			}
			seen[key] = true
			merged = append(merged, row)
		}
	}
	base := input
	if fi, _ := os.Stat(input); fi != nil && !fi.IsDir() {
		base = filepath.Dir(input)
	}
	dir := outDir(base)
	out := filepath.Join(dir, "合并去重结果.csv")
	if err := writeCSV(out, merged); err != nil {
		return "", err
	}
	logf("合并完成：%d 个文件，数据行 %d，去掉重复 %d，保留 %d 行（含表头）",
		len(files), total, dup, len(merged))
	logf("输出：%s", out)
	saveLog(dir)
	return out, nil
}

// ---------- 功能2：CSV编码互转 ----------
func convertCSV(input, direction string) (string, error) {
	files, err := collectFiles(input, ".csv")
	if err != nil {
		return "", err
	}
	if len(files) == 0 {
		return "", fmt.Errorf("没找到 CSV 文件：%s", input)
	}
	base := input
	if fi, _ := os.Stat(input); fi != nil && !fi.IsDir() {
		base = filepath.Dir(input)
	}
	dir := outDir(base)
	ok := 0
	for _, f := range files {
		text, enc, err := readTextFile(f)
		if err != nil {
			logf("跳过 %s（%v）", filepath.Base(f), err)
			continue
		}
		name := strings.TrimSuffix(filepath.Base(f), filepath.Ext(f))
		var outPath string
		var data []byte
		if direction == "gbk" { // 转 GBK
			data, err = encodeGBK(text)
			outPath = filepath.Join(dir, name+"_GBK.csv")
		} else { // 转 UTF-8（带BOM）
			data = append([]byte{0xEF, 0xBB, 0xBF}, []byte(text)...)
			outPath = filepath.Join(dir, name+"_UTF8.csv")
		}
		if err != nil {
			logf("跳过 %s（转码失败：%v）", filepath.Base(f), err)
			continue
		}
		if err := os.WriteFile(outPath, data, 0644); err != nil {
			logf("跳过 %s（写入失败：%v）", filepath.Base(f), err)
			continue
		}
		ok++
		logf("%s（原编码 %s）-> %s", filepath.Base(f), enc, filepath.Base(outPath))
	}
	logf("转码完成：成功 %d/%d，输出目录 %s", ok, len(files), dir)
	saveLog(dir)
	return dir, nil
}

// ---------- xlsx 读写（zip+XML，标准库实现） ----------
type sheetData struct {
	Name string
	Rows [][]string
}

type workbookXML struct {
	Sheets []struct {
		Name string `xml:"name,attr"`
		RID  string `xml:"{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id,attr"`
	} `xml:"sheets>sheet"`
}

type relsXML struct {
	Rels []struct {
		ID     string `xml:"Id,attr"`
		Target string `xml:"Target,attr"`
	} `xml:"Relationship"`
}

type sharedStringsXML struct {
	Items []struct {
		Text string `xml:"t"`
		Runs []struct {
			Text string `xml:"t"`
		} `xml:"r"`
	} `xml:"si"`
}

type sheetXML struct {
	Rows []struct {
		Cells []struct {
			Ref    string `xml:"r,attr"`
			Type   string `xml:"t,attr"`
			Value  string `xml:"v"`
			Inline *struct {
				Text string `xml:"t"`
			} `xml:"is"`
		} `xml:"c"`
	} `xml:"sheetData>row"`
}

func colIndex(ref string) int {
	n := 0
	for _, c := range ref {
		if c >= 'A' && c <= 'Z' {
			n = n*26 + int(c-'A'+1)
		} else if c >= 'a' && c <= 'z' {
			n = n*26 + int(c-'a'+1)
		} else {
			break
		}
	}
	return n - 1
}

func colName(idx int) string {
	s := ""
	for idx >= 0 {
		s = string(rune('A'+idx%26)) + s
		idx = idx/26 - 1
	}
	return s
}

func readXLSX(path string) ([]sheetData, error) {
	zr, err := zip.OpenReader(path)
	if err != nil {
		return nil, err
	}
	defer zr.Close()
	parts := map[string]*zip.File{}
	for _, f := range zr.File {
		parts[f.Name] = f
	}
	readPart := func(name string) ([]byte, error) {
		f, ok := parts[name]
		if !ok {
			return nil, fmt.Errorf("xlsx 内部缺少 %s", name)
		}
		rc, err := f.Open()
		if err != nil {
			return nil, err
		}
		defer rc.Close()
		return io.ReadAll(rc)
	}
	var shared []string
	if b, err := readPart("xl/sharedStrings.xml"); err == nil {
		var ss sharedStringsXML
		if err := xml.Unmarshal(b, &ss); err == nil {
			for _, it := range ss.Items {
				if len(it.Runs) > 0 {
					var sb strings.Builder
					for _, r := range it.Runs {
						sb.WriteString(r.Text)
					}
					shared = append(shared, sb.String())
				} else {
					shared = append(shared, it.Text)
				}
			}
		}
	}
	wbBytes, err := readPart("xl/workbook.xml")
	if err != nil {
		return nil, err
	}
	var wb workbookXML
	if err := xml.Unmarshal(wbBytes, &wb); err != nil {
		return nil, err
	}
	relMap := map[string]string{}
	if b, err := readPart("xl/_rels/workbook.xml.rels"); err == nil {
		var rels relsXML
		if err := xml.Unmarshal(b, &rels); err == nil {
			for _, r := range rels.Rels {
				t := r.Target
				if !strings.HasPrefix(t, "xl/") && !strings.HasPrefix(t, "/") {
					t = "xl/" + t
				}
				relMap[r.ID] = strings.TrimPrefix(t, "/")
			}
		}
	}
	var sheets []sheetData
	for i, sh := range wb.Sheets {
		target := relMap[sh.RID]
		if target == "" {
			target = fmt.Sprintf("xl/worksheets/sheet%d.xml", i+1)
		}
		b, err := readPart(target)
		if err != nil {
			logf("跳过 Sheet「%s」（%v）", sh.Name, err)
			continue
		}
		var sx sheetXML
		if err := xml.Unmarshal(b, &sx); err != nil {
			return nil, fmt.Errorf("解析 Sheet「%s」失败：%v", sh.Name, err)
		}
		var rows [][]string
		for _, r := range sx.Rows {
			maxCol := -1
			vals := map[int]string{}
			for _, c := range r.Cells {
				ci := colIndex(c.Ref)
				if ci < 0 {
					ci = len(vals)
				}
				v := c.Value
				switch c.Type {
				case "s":
					if idx, err := strconv.Atoi(v); err == nil && idx >= 0 && idx < len(shared) {
						v = shared[idx]
					}
				case "inlineStr":
					if c.Inline != nil {
						v = c.Inline.Text
					}
				}
				vals[ci] = v
				if ci > maxCol {
					maxCol = ci
				}
			}
			row := make([]string, maxCol+1)
			for ci, v := range vals {
				row[ci] = v
			}
			rows = append(rows, row)
		}
		sheets = append(sheets, sheetData{Name: sh.Name, Rows: rows})
	}
	return sheets, nil
}

func xmlEscape(s string) string {
	var buf bytes.Buffer
	_ = xml.EscapeText(&buf, []byte(s))
	return buf.String()
}

func isNumber(s string) bool {
	if s == "" {
		return false
	}
	_, err := strconv.ParseFloat(s, 64)
	return err == nil && !strings.HasPrefix(s, "0") || s == "0"
}

func writeXLSX(path string, sheets []sheetData) error {
	f, err := os.Create(path)
	if err != nil {
		return err
	}
	defer f.Close()
	zw := zip.NewWriter(f)
	defer zw.Close()
	write := func(name, content string) error {
		w, err := zw.Create(name)
		if err != nil {
			return err
		}
		_, err = w.Write([]byte(content))
		return err
	}
	var overrides, sheetTags, relTags strings.Builder
	for i, sh := range sheets {
		overrides.WriteString(fmt.Sprintf(
			`<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`, i+1))
		sheetTags.WriteString(fmt.Sprintf(
			`<sheet name="%s" sheetId="%d" r:id="rId%d"/>`, xmlEscape(sh.Name), i+1, i+1))
		relTags.WriteString(fmt.Sprintf(
			`<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet%d.xml"/>`, i+1, i+1))
	}
	if err := write("[Content_Types].xml",
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`+
			`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`+
			`<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`+
			`<Default Extension="xml" ContentType="application/xml"/>`+
			`<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>`+
			overrides.String()+`</Types>`); err != nil {
		return err
	}
	if err := write("_rels/.rels",
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`+
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`+
			`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>`+
			`</Relationships>`); err != nil {
		return err
	}
	if err := write("xl/workbook.xml",
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`+
			`<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" `+
			`xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>`+
			sheetTags.String()+`</sheets></workbook>`); err != nil {
		return err
	}
	if err := write("xl/_rels/workbook.xml.rels",
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`+
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`+
			relTags.String()+`</Relationships>`); err != nil {
		return err
	}
	for i, sh := range sheets {
		var sb strings.Builder
		sb.WriteString(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
			`<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>`)
		for ri, row := range sh.Rows {
			sb.WriteString(fmt.Sprintf(`<row r="%d">`, ri+1))
			for ci, v := range row {
				if v == "" {
					continue
				}
				ref := fmt.Sprintf("%s%d", colName(ci), ri+1)
				if isNumber(v) {
					sb.WriteString(fmt.Sprintf(`<c r="%s"><v>%s</v></c>`, ref, v))
				} else {
					sb.WriteString(fmt.Sprintf(
						`<c r="%s" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>`,
						ref, xmlEscape(v)))
				}
			}
			sb.WriteString(`</row>`)
		}
		sb.WriteString(`</sheetData></worksheet>`)
		if err := write(fmt.Sprintf("xl/worksheets/sheet%d.xml", i+1), sb.String()); err != nil {
			return err
		}
	}
	return nil
}

// ---------- 功能3：Excel多Sheet合并 ----------
func mergeXLSX(input string) (string, error) {
	files, err := collectFiles(input, ".xlsx")
	if err != nil {
		return "", err
	}
	if len(files) == 0 {
		return "", fmt.Errorf("没找到 xlsx 文件：%s", input)
	}
	var header []string
	var merged [][]string
	sheetCount := 0
	for _, f := range files {
		sheets, err := readXLSX(f)
		if err != nil {
			logf("跳过 %s（%v）", filepath.Base(f), err)
			continue
		}
		for _, sh := range sheets {
			if len(sh.Rows) == 0 {
				continue
			}
			sheetCount++
			logf("读取 %s / Sheet「%s」（%d 行）", filepath.Base(f), sh.Name, len(sh.Rows))
			for i, row := range sh.Rows {
				if i == 0 {
					if header == nil {
						header = append([]string{"来源文件", "来源Sheet"}, row...)
						merged = append(merged, header)
					}
					continue
				}
				merged = append(merged,
					append([]string{filepath.Base(f), sh.Name}, row...))
			}
		}
	}
	if header == nil {
		return "", fmt.Errorf("没有读到任何数据")
	}
	base := input
	if fi, _ := os.Stat(input); fi != nil && !fi.IsDir() {
		base = filepath.Dir(input)
	}
	dir := outDir(base)
	out := filepath.Join(dir, "多Sheet合并总表.xlsx")
	if err := writeXLSX(out, []sheetData{{Name: "合并总表", Rows: merged}}); err != nil {
		return "", err
	}
	logf("合并完成：%d 个文件、%d 个Sheet，总表 %d 行（含表头）", len(files), sheetCount, len(merged))
	logf("输出：%s", out)
	saveLog(dir)
	return out, nil
}

// ---------- 功能4：Excel按列拆分 ----------
func sanitize(name string) string {
	r := strings.NewReplacer("/", "_", "\\", "_", ":", "_", "*", "_",
		"?", "_", "\"", "_", "<", "_", ">", "_", "|", "_")
	name = strings.TrimSpace(r.Replace(name))
	if name == "" {
		name = "空值"
	}
	if len([]rune(name)) > 50 {
		name = string([]rune(name)[:50])
	}
	return name
}

func splitXLSX(input, column string) (string, error) {
	sheets, err := readXLSX(input)
	if err != nil {
		return "", err
	}
	if len(sheets) == 0 || len(sheets[0].Rows) < 2 {
		return "", fmt.Errorf("第一个 Sheet 没有数据行")
	}
	rows := sheets[0].Rows
	header := rows[0]
	colIdx := -1
	if n, err := strconv.Atoi(column); err == nil {
		colIdx = n - 1
	} else {
		for i, h := range header {
			if strings.TrimSpace(h) == column {
				colIdx = i
				break
			}
		}
	}
	if colIdx < 0 || colIdx >= len(header) {
		return "", fmt.Errorf("找不到列「%s」，表头是：%s", column, strings.Join(header, "、"))
	}
	groups := map[string][][]string{}
	var order []string
	for _, row := range rows[1:] {
		v := ""
		if colIdx < len(row) {
			v = strings.TrimSpace(row[colIdx])
		}
		if _, ok := groups[v]; !ok {
			order = append(order, v)
		}
		groups[v] = append(groups[v], row)
	}
	dir := outDir(filepath.Dir(input))
	for _, v := range order {
		outRows := append([][]string{header}, groups[v]...)
		out := filepath.Join(dir, sanitize(v)+".xlsx")
		if err := writeXLSX(out, []sheetData{{Name: "Sheet1", Rows: outRows}}); err != nil {
			logf("写入 %s 失败：%v", out, err)
			continue
		}
		logf("%s：%d 行 -> %s", v, len(groups[v]), filepath.Base(out))
	}
	logf("拆分完成：按列「%s」拆成 %d 个文件，输出目录 %s", header[colIdx], len(order), dir)
	saveLog(dir)
	return dir, nil
}

// ---------- 交互菜单 ----------
func prompt(reader *bufio.Reader, label string) string {
	fmt.Print(label)
	s, _ := reader.ReadString('\n')
	return strings.Trim(strings.TrimSpace(s), "\"")
}

func menu() {
	reader := bufio.NewReader(os.Stdin)
	fmt.Println("==============================================")
	fmt.Println("  CSV / Excel 批处理助手（免环境，双击即用）")
	fmt.Println("  原文件不会被修改，结果输出到新的文件夹")
	fmt.Println("==============================================")
	for {
		fmt.Println("\n请选择功能（输入数字回车）：")
		fmt.Println("  1  多个CSV合并 + 去重（输入文件夹路径）")
		fmt.Println("  2  CSV编码互转 GBK <-> UTF-8（解决Excel打开乱码）")
		fmt.Println("  3  Excel多Sheet合并成总表（输入文件或文件夹路径）")
		fmt.Println("  4  Excel按指定列拆分成多个文件")
		fmt.Println("  0  退出")
		choice := prompt(reader, "你的选择：")
		var err error
		switch choice {
		case "1":
			p := prompt(reader, "把装CSV的文件夹拖进来或粘贴路径，回车：")
			_, err = mergeCSV(p)
		case "2":
			p := prompt(reader, "把CSV文件或文件夹拖进来或粘贴路径，回车：")
			d := prompt(reader, "转成哪种？输入 1=UTF-8（Excel打开不乱码） 2=GBK：")
			dir := "utf8"
			if d == "2" {
				dir = "gbk"
			}
			_, err = convertCSV(p, dir)
		case "3":
			p := prompt(reader, "把xlsx文件或文件夹拖进来或粘贴路径，回车：")
			_, err = mergeXLSX(p)
		case "4":
			p := prompt(reader, "把xlsx文件拖进来或粘贴路径，回车：")
			c := prompt(reader, "按哪一列拆？输入列名（如：部门）或列号（如：3）：")
			_, err = splitXLSX(p, c)
		case "0":
			return
		default:
			fmt.Println("输入不对，请输入 0-4")
			continue
		}
		if err != nil {
			logf("出错了：%v", err)
		}
		prompt(reader, "\n按回车继续…")
	}
}

func main() {
	args := os.Args[1:]
	if len(args) == 0 {
		menu()
		return
	}
	var err error
	switch args[0] {
	case "merge-csv":
		if len(args) < 2 {
			err = fmt.Errorf("用法：merge-csv <文件夹或文件>")
			break
		}
		_, err = mergeCSV(args[1])
	case "convert":
		if len(args) < 3 {
			err = fmt.Errorf("用法：convert <文件或文件夹> <utf8|gbk>")
			break
		}
		_, err = convertCSV(args[1], args[2])
	case "merge-xlsx":
		if len(args) < 2 {
			err = fmt.Errorf("用法：merge-xlsx <文件或文件夹>")
			break
		}
		_, err = mergeXLSX(args[1])
	case "split-xlsx":
		if len(args) < 3 {
			err = fmt.Errorf("用法：split-xlsx <文件> <列名或列号>")
			break
		}
		_, err = splitXLSX(args[1], args[2])
	default:
		// 拖放文件到 exe 上：按扩展名猜功能
		ext := strings.ToLower(filepath.Ext(args[0]))
		switch ext {
		case ".csv":
			_, err = mergeCSV(filepath.Dir(args[0]))
		case ".xlsx":
			_, err = mergeXLSX(args[0])
		default:
			menu()
			return
		}
	}
	if err != nil {
		fmt.Println("出错了：", err)
		os.Exit(1)
	}
}
