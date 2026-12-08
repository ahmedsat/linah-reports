package main

import (
	"bytes"
	_ "embed"
	"errors"
	"fmt"
	"log"
	"os"
	"path"
	"path/filepath"
	"regexp"
	"strconv"
	"strings"
	"time"

	"github.com/xuri/excelize/v2"
)

var out *excelize.File

const outputFileName = "output.xlsx"

var (
	dateRE = regexp.MustCompile(`(\d{1,2})[-_](\d{1,2})(?:[-_](\d{2,4}))?`)
	osRE   = regexp.MustCompile(`(?i)os\s*(\d{1,2})\b`)
)

type supplier struct {
	Name string
	City string
}

var supplierCodes map[string]supplier

//go:embed output-template.xlsx
var templateXLSX []byte

// inputKey aggregates the grade-level view (the input sheet).
type inputKey struct {
	Date  string
	Code  string
	Grade string
}

// outputKey aggregates the size-level view (the output sheet).
type outputKey struct {
	Date  string
	Code  string
	Size  string
	Color string
	Grade string
}

var (
	inputTotals  map[inputKey]float64
	inputOrder   []inputKey
	outputTotals map[outputKey]float64
	outputOrder  []outputKey
)

func main() {
	if err := run(); err != nil {
		log.Print(err)
		appendErrorLog(err)
		os.Exit(1)
	}
}

func appendErrorLog(err error) {
	f, openErr := os.OpenFile("error.txt", os.O_APPEND|os.O_CREATE|os.O_WRONLY, 0o644)
	if openErr != nil {
		return
	}
	defer f.Close()

	fmt.Fprintf(f, "%s %v\n", time.Now().Format("2006-01-02 15:04:05"), err)
}

func run() error {
	var err error

	out, err = excelize.OpenReader(bytes.NewReader(templateXLSX))
	if err != nil {
		return err
	}
	defer func() {
		if out != nil {
			out.Close()
		}
	}()

	if err := loadSuppliers(); err != nil {
		return err
	}

	inputTotals = make(map[inputKey]float64)
	outputTotals = make(map[outputKey]float64)
	inputOrder = nil
	outputOrder = nil

	InputDataDir, ok := os.LookupEnv("INPUT_DATA_DIR")
	if !ok {
		InputDataDir = "./"
	}

	entries, err := os.ReadDir(InputDataDir)
	if err != nil {
		return err
	}

	for _, e := range entries {
		name := e.Name()
		if e.IsDir() {
			continue
		}
		if strings.Contains(name, "Zone.Identifier") { // NOTE - ignore the shitty files Microslop creates
			continue
		}

		if isInputFile(name) {
			if err := processFile(path.Join(InputDataDir, name)); err != nil {
				return err
			}
		}
	}

	if len(inputOrder) == 0 && len(outputOrder) == 0 {
		return fmt.Errorf("no data rows were written; %s was not updated", outputFileName)
	}

	inputRows, err := writeInputRows()
	if err != nil {
		return err
	}
	outputRows, err := writeOutputRows()
	if err != nil {
		return err
	}

	// Excelize does not update the worksheet <dimension> when rows are duplicated,
	// so SheetJS (used by the website) reads only the template's first data row.
	if err := out.SetSheetDimension("input", fmt.Sprintf("A1:F%d", inputRows+1)); err != nil {
		return err
	}
	if err := out.SetSheetDimension("output", fmt.Sprintf("A1:H%d", outputRows+1)); err != nil {
		return err
	}

	tmpName := "output.tmp.xlsx"
	if err := out.SaveAs(tmpName); err != nil {
		return err
	}
	if err := out.Close(); err != nil {
		return err
	}
	out = nil

	return replaceOutput(tmpName)
}

func replaceOutput(tmpName string) error {
	if err := os.Rename(tmpName, outputFileName); err == nil {
		return nil
	}

	// Windows does not overwrite an existing file with os.Rename.
	if err := os.Remove(outputFileName); err != nil && !errors.Is(err, os.ErrNotExist) {
		return err
	}
	return os.Rename(tmpName, outputFileName)
}

func processFile(path string) error {
	f, err := excelize.OpenFile(path)
	if err != nil {
		return fmt.Errorf("can not open file %s: %w", path, err)
	}
	defer f.Close()

	for _, sheet := range f.GetSheetList() {
		if code := ExtractOSCode(sheet); code != "" {
			if err := handelSheet(f, sheet, code); err != nil {
				return err
			}
		}
	}
	return nil
}

func loadSuppliers() error {

	rows, err := out.GetRows("اكواد الموردين")
	if err != nil {
		return err
	}

	supplierCodes = make(map[string]supplier, len(rows))
	for _, row := range rows[1:] {
		if len(row) < 3 {
			continue
		}
		code := strings.TrimSpace(row[0])
		if code == "" {
			continue
		}
		supplierCodes[code] = supplier{
			Name: strings.TrimSpace(row[1]),
			City: strings.TrimSpace(row[2]),
		}
	}
	return nil
}

func isInputFile(name string) bool {
	if !strings.EqualFold(filepath.Ext(name), ".xlsx") {
		return false
	}
	return dateRE.MatchString(name)
}

func ExtractDateFromFilename(filename string) (string, error) {
	match := dateRE.FindStringSubmatch(filepath.Base(filename))
	if match == nil {
		return "", fmt.Errorf("no date found in filename: %s", filename)
	}

	day, month, year := match[1], match[2], match[3]
	var (
		t   time.Time
		err error
	)

	switch len(year) {
	case 0:
		t, err = time.Parse("2-1", day+"-"+month)
		if err == nil {
			t = t.AddDate(time.Now().Year()-t.Year(), 0, 0)
		}
	case 2:
		t, err = time.Parse("2-1-06", day+"-"+month+"-"+year)
	case 4:
		t, err = time.Parse("2-1-2006", day+"-"+month+"-"+year)
	default:
		return "", fmt.Errorf("unsupported year %q in filename: %s", year, filename)
	}
	if err != nil {
		return "", err
	}

	return t.Format("02/01/2006"), nil
}

func ExtractOSCode(s string) string {
	match := osRE.FindStringSubmatch(s)

	if match == nil {
		return ""
	}

	return "os" + strings.ToLower(match[1])
}

var (
	sizeNames = map[string]string{
		"S":  "Small",
		"M":  "Medium",
		"L":  "Large",
		"J":  "Jumbo",
		"SJ": "Super Jumbo",
	}
	colorNames = map[string]string{
		"D":      "Dark",
		"L":      "Light",
		"L1":     "Light 1",
		"LIGHT1": "Light 1",
	}
)

// parseSizeCode splits a size code such as S.D.A into its size, color and grade.
// A Super Jumbo code may omit the color (S.J.A).
func parseSizeCode(code string) (size, color, grade string, err error) {
	code = strings.Join(strings.Fields(code), " ")
	switch code {
	case "اندر سايز":
		return "Under Size", "", "", nil
	case "تحت التصنيع":
		return "Under Processing", "", "", nil
	}

	var parts []string
	if strings.Contains(code, ".") {
		parts = strings.Split(code, ".")
	} else {
		parts = strings.Fields(code)
	}

	cleaned := parts[:0]
	for _, part := range parts {
		if part = strings.TrimSpace(part); part != "" {
			cleaned = append(cleaned, part)
		}
	}
	parts = cleaned
	if len(parts) == 0 {
		return "", "", "", fmt.Errorf("empty size code")
	}

	sizeToken := strings.ToUpper(parts[0])
	if sizeToken == "S" && len(parts) > 1 && strings.ToUpper(parts[1]) == "J" {
		sizeToken = "SJ"
		parts = append([]string{parts[0]}, parts[2:]...)
	}

	size, ok := sizeNames[sizeToken]
	if !ok {
		return "", "", "", fmt.Errorf("size code %q is unknown", code)
	}

	rest := parts[1:]
	switch len(rest) {
	case 0:
	case 1:
		if c, ok := colorNames[strings.ToUpper(rest[0])]; ok {
			color = c
		} else {
			grade = rest[0]
		}
	case 2:
		c, ok := colorNames[strings.ToUpper(rest[0])]
		if !ok {
			return "", "", "", fmt.Errorf("color code %q is unknown in size code %q", rest[0], code)
		}
		color = c
		grade = rest[1]
	default:
		return "", "", "", fmt.Errorf("size code %q has too many parts", code)
	}

	// Jumbo and Super Jumbo have no meaningful color distinction.
	if size == "Jumbo" || size == "Super Jumbo" {
		color = ""
	}

	return size, color, grade, nil
}

// translateGrade maps the grade recorded in column G of the source workbook to
// the same labels used by the grades report.
func translateGrade(text string) (string, error) {
	switch text {
	case "مطوق":
		return "Golden Crown", nil
	case "1":
		return "Grade 1", nil
	case "2":
		return "Grade 2", nil
	case "3":
		return "Grade 3", nil
	case "4":
		return "Grade 4", nil
	case "4 بقايا اتربه", "بقايا اتربه":
		return "Grade 4 (Dust Remains)", nil
	case "مرطب":
		return "Rutab", nil
	case "هالك":
		return "Waste", nil
	case "جاف":
		return "Dry", nil
	case "تحت التصنيع":
		return "Under Processing", nil
	case "هالك تصنيع", "Production Waste", "production waste", "PRODUCTION WASTE":
		return "Production Waste", nil
	case "هالك كمبوست", "Compost Waste", "compost waste", "COMPOST WASTE":
		return "Compost Waste", nil
	case "حشف", "Hashaf", "hashaf", "HASHAF":
		return "Hashaf", nil
	default:
		return "", fmt.Errorf("grade `%s` is unknown", text)
	}
}

// translateOutGrade maps the size-code letter returned by parseSizeCode (e.g., "A","B","C","D")
// to the same labels used by the grades report ("Grade 1".."Grade 4").
func translateOutGrade(letter string) (string, error) {
	switch strings.ToUpper(letter) {
	case "A":
		return "Grade 1", nil
	case "B":
		return "Grade 2", nil
	case "C":
		return "Grade 3", nil
	case "D":
		return "Grade 4", nil
	default:
		if letter == "" {
			return "", nil
		}
		return "", fmt.Errorf("unknown output grade %q", letter)
	}
}

func addInput(key inputKey, quantity float64) {
	if _, ok := inputTotals[key]; !ok {
		inputOrder = append(inputOrder, key)
	}
	inputTotals[key] += quantity
}

func addOutput(key outputKey, quantity float64) {
	if _, ok := outputTotals[key]; !ok {
		outputOrder = append(outputOrder, key)
	}
	outputTotals[key] += quantity
}

func handelSheet(file *excelize.File, sheet, code string) error {
	const (
		rowWidth = 13
		startRow = 4
	)

	date, err := ExtractDateFromFilename(file.Path)
	if err != nil {
		return err
	}
	if _, ok := supplierCodes[code]; !ok {
		return fmt.Errorf("unknown supplier code %q for date %s", code, date)
	}

	rows, err := file.GetRows(sheet)
	if err != nil {
		return err
	}

	// Column G (ملاحظات) carries the grade. A blank cell continues the grade
	// recorded above it.
	gradeText := ""

	for _, row := range rows[startRow:] {
		for len(row) < rowWidth {
			row = append(row, "")
		}
		if v, err := strconv.ParseFloat(strings.TrimSpace(row[0]), 64); err == nil && v == 0 {
			break
		}

		row[7] = strings.ReplaceAll(strings.TrimSpace(row[7]), " ", "")
		if row[7] == "" {
			row[7] = code
		}
		if row[7] != code {
			return fmt.Errorf("conflict codes `%s` and `%s`", code, row[7])
		}

		if g := strings.TrimSpace(row[6]); g != "" {
			gradeText = g
		}

		quantity, err := strconv.ParseFloat(strings.TrimSpace(row[9]), 64)
		if err != nil {
			return fmt.Errorf("quantity \"%s\", is not a number", row[9])
		}
		if quantity == 0 {
			continue
		}

		sizeCode := strings.Join(strings.Fields(row[12]), " ")
		if sizeCode == "" {
			return fmt.Errorf("missing size code for date %s code %s quantity %q", date, code, row[9])
		}

		size, color, outGradeFromParse, err := parseSizeCode(sizeCode)
		if err != nil {
			return fmt.Errorf("date %s code %s: %w", date, code, err)
		}

		if gradeText == "" {
			return fmt.Errorf("missing grade for date %s code %s", date, code)
		}
		inGrade, err := translateGrade(gradeText)
		if err != nil {
			return fmt.Errorf("date %s code %s: %w", date, code, err)
		}

		// Translate the size-code grade letter (A/B/C/D) to the same labels
		// used by the grades report so input and output share the same list.
		outGradeTranslated, err := translateOutGrade(outGradeFromParse)
		if err != nil {
			return fmt.Errorf("date %s code %s: %w", date, code, err)
		}

		addInput(inputKey{Date: date, Code: code, Grade: inGrade}, quantity)
		addOutput(outputKey{Date: date, Code: code, Size: size, Color: color, Grade: outGradeTranslated}, quantity)
	}

	return nil
}

func writeInputRows() (int, error) {
	const sheet = "input"

	row := 2
	for _, key := range inputOrder {
		if err := out.DuplicateRow(sheet, row); err != nil {
			return 0, err
		}
		if err := out.SetCellStr(sheet, fmt.Sprintf("A%d", row), key.Date); err != nil {
			return 0, err
		}
		if err := out.SetCellStr(sheet, fmt.Sprintf("B%d", row), key.Code); err != nil {
			return 0, err
		}
		if err := out.SetCellFloat(sheet, fmt.Sprintf("C%d", row), inputTotals[key], 2, 64); err != nil {
			return 0, err
		}
		if err := out.SetCellStr(sheet, fmt.Sprintf("D%d", row), key.Grade); err != nil {
			return 0, err
		}
		if err := setSupplierCells(sheet, key.Code, row, "E", "F"); err != nil {
			return 0, err
		}
		row++
	}

	if len(inputOrder) > 0 {
		if err := out.RemoveRow(sheet, row); err != nil {
			return 0, err
		}
	}
	return len(inputOrder), nil
}

func writeOutputRows() (int, error) {
	const sheet = "output"

	row := 2
	for _, key := range outputOrder {
		if err := out.DuplicateRow(sheet, row); err != nil {
			return 0, err
		}
		if err := out.SetCellStr(sheet, fmt.Sprintf("A%d", row), key.Date); err != nil {
			return 0, err
		}
		if err := out.SetCellStr(sheet, fmt.Sprintf("B%d", row), key.Code); err != nil {
			return 0, err
		}
		if err := out.SetCellFloat(sheet, fmt.Sprintf("C%d", row), outputTotals[key], 2, 64); err != nil {
			return 0, err
		}
		if err := out.SetCellStr(sheet, fmt.Sprintf("D%d", row), key.Size); err != nil {
			return 0, err
		}
		if err := out.SetCellStr(sheet, fmt.Sprintf("E%d", row), key.Color); err != nil {
			return 0, err
		}
		if err := out.SetCellStr(sheet, fmt.Sprintf("F%d", row), key.Grade); err != nil {
			return 0, err
		}
		if err := setSupplierCells(sheet, key.Code, row, "G", "H"); err != nil {
			return 0, err
		}
		row++
	}

	if len(outputOrder) > 0 {
		if err := out.RemoveRow(sheet, row); err != nil {
			return 0, err
		}
	}
	return len(outputOrder), nil
}

func setSupplierCells(sheet, code string, row int, nameCol, cityCol string) error {
	info := supplierCodes[code]
	if err := out.SetCellStr(sheet, fmt.Sprintf("%s%d", nameCol, row), info.Name); err != nil {
		return err
	}
	if err := out.SetCellStr(sheet, fmt.Sprintf("%s%d", cityCol, row), info.City); err != nil {
		return err
	}
	return nil
}
