package excelwriter

import (
	"encoding"
	"encoding/json"
	"errors"
	"fmt"
	"reflect"
	"sort"
	"strconv"
	"strings"
	"unsafe"

	"github.com/xuri/excelize/v2"
)

type Writer interface {
	WriteRow(r any) error
}

type excelWriter struct {
	file              *excelize.File
	sheet             string
	curHeaders        []string
	globalHeaderIndex map[string]int
	nextRow           int
	colStyles         map[string]int
}

type excelMap []reflect.Value

func (m excelMap) Len() int {
	return len(m)
}

func (m excelMap) Less(i, j int) bool {
	mi := m[i]
	mj := m[j]

	if mi.Kind() == reflect.String && mj.Kind() == reflect.String {
		return mi.String() < mj.String()
	}

	if tm, ok := mi.Interface().(encoding.TextMarshaler); ok {
		ti, err := tm.MarshalText()
		if err != nil {
			panic(err)
		}
		if tm, ok := mj.Interface().(encoding.TextMarshaler); ok {
			tj, err := tm.MarshalText()
			if err != nil {
				panic(err)
			}
			return string(ti) < string(tj)
		}
	}

	return fmt.Sprint(mi.Interface()) < fmt.Sprint(mj.Interface())
}

func (m excelMap) Swap(i, j int) {
	m[i], m[j] = m[j], m[i]
}

func New(f *excelize.File) Writer {
	return &excelWriter{
		file:              f,
		sheet:             "Sheet1",
		curHeaders:        []string{},
		globalHeaderIndex: make(map[string]int),
		nextRow:           1,
		colStyles:         make(map[string]int),
	}
}

func (ew *excelWriter) WriteRow(r any) error {
	v := reflect.ValueOf(r)
	t := reflect.TypeOf(r)

	if (v.Kind() == reflect.Interface || v.Kind() == reflect.Ptr) && !v.IsNil() {
		v = v.Elem()
		t = t.Elem()
	}

	switch v.Kind() {
	case reflect.Ptr:
		if !v.IsNil() {
			return ew.WriteRow(v.Interface())
		} else {
			return errors.New("pointer is nil")
		}
	case reflect.Struct:
		return ew.writeStruct(v, t)
	case reflect.Map:
		return ew.writeMap(v)
	default:
		return errors.New("unsupported type")
	}
}

func (ew *excelWriter) writeStruct(v reflect.Value, t reflect.Type) error {
	ew.curHeaders = []string{}
	rowData := make(map[string]any)
	for i := 0; i < v.NumField(); i++ {
		field := t.Field(i)
		tag := field.Tag.Get("xlsx")
		if tag == "-" {
			continue
		}
		fieldName, numFmt, err := parseTag(tag, field.Name)
		if err != nil {
			return err
		}
		if numFmt != "" {
			numFmtInt, err := strconv.Atoi(numFmt)
			if err != nil {
				return err
			}
			styleID, err := ew.file.NewStyle(&excelize.Style{NumFmt: numFmtInt})
			if err != nil {
				return err
			}
			ew.colStyles[fieldName] = styleID
		}

		fieldValue := v.Field(i)
		if !fieldValue.CanInterface() {
			fieldValue = reflect.NewAt(fieldValue.Type(), unsafe.Pointer(fieldValue.UnsafeAddr())).Elem()
		}

		if fieldValue.Kind() == reflect.Func || fieldValue.Kind() == reflect.Chan {
			continue
		}

		ew.curHeaders = append(ew.curHeaders, fieldName)

		ew.updateGlobalHeadersIndexs(fieldName)

		rowData[fieldName] = fieldValue.Interface()

	}
	return ew.writeRowData(rowData)
}

func (ew *excelWriter) writeMap(v reflect.Value) error {
	ew.curHeaders = []string{}
	rowData := make(map[string]any)

	sortedMap := excelMap(v.MapKeys())
	sort.Sort(sortedMap)

	for _, key := range sortedMap {
		strKey := fmt.Sprintf("%v", key.Interface())
		if textMarshaler, ok := key.Interface().(encoding.TextMarshaler); ok {
			text, err := textMarshaler.MarshalText()
			if err != nil {
				return err
			}
			strKey = string(text)
		}
		ew.curHeaders = append(ew.curHeaders, strKey)

		ew.updateGlobalHeadersIndexs(strKey)

		rowData[strKey] = v.MapIndex(key).Interface()
	}
	return ew.writeRowData(rowData)
}

func (ew *excelWriter) writeRowData(rowData map[string]any) error {

	if len(ew.curHeaders) == 0 {
		return nil
	}

	err := ew.writeDownHeaders()
	if err != nil {
		return err
	}

	row := make([]any, len(ew.globalHeaderIndex))

	for _, header := range ew.curHeaders {
		if elementInColumn, exists := rowData[header]; exists {
			cellValue := formatCellValue(elementInColumn)
			row[ew.globalHeaderIndex[header]] = cellValue
		} else {
			panic("IMPOSSIBLE")
		}
	}

	rowRef := fmt.Sprintf("A%d", ew.nextRow+1)

	err = ew.file.SetSheetRow(ew.sheet, rowRef, &row)

	if err != nil {
		return err
	}

	for _, header := range ew.curHeaders {
		if styleID, ok := ew.colStyles[header]; ok {
			cellRef, _ := excelize.CoordinatesToCellName(ew.globalHeaderIndex[header]+1, ew.nextRow+1)
			err := ew.file.SetCellStyle(ew.sheet, cellRef, cellRef, styleID)
			if err != nil {
				return err
			}
		}
	}
	ew.nextRow++
	return nil
}

func (ew *excelWriter) writeDownHeaders() error {

	orderedHeadersMap := make(map[int]string)

	for header, order := range ew.globalHeaderIndex {
		orderedHeadersMap[order] = header
	}

	orderedHeaders := []string{}

	for i := 0; i < len(orderedHeadersMap); i++ {
		if _, exists := orderedHeadersMap[i]; !exists {
			panic("ERROR")
		}
		orderedHeaders = append(orderedHeaders, orderedHeadersMap[i])
	}
	err := ew.file.SetSheetRow(ew.sheet, "A1", &orderedHeaders)

	if err != nil {
		return err
	}

	return nil
}

func (ew *excelWriter) updateGlobalHeadersIndexs(colName string) {
	if _, exists := ew.globalHeaderIndex[colName]; !exists {
		ew.globalHeaderIndex[colName] = len(ew.globalHeaderIndex)
	}
}

func formatCellValue(value any) any {
	v := reflect.ValueOf(value)

	if textMarshaler, ok := v.Interface().(encoding.TextMarshaler); ok {
		text, err := textMarshaler.MarshalText()
		if err != nil {
			panic("ERROR TYPE ASSERTION")
		}
		return string(text)
	}

	switch v.Kind() {
	case reflect.Ptr:
		if !v.IsNil() {
			return formatCellValue(v.Elem().Interface())
		}
	case reflect.Struct, reflect.Map, reflect.Slice, reflect.Array:
		bytes, err := json.Marshal(value)
		if err != nil {
			return fmt.Sprintf("%v", value)
		}
		return string(bytes)
	default:
		return value
	}
	return fmt.Sprintf("%v", value)
}

func parseTag(tag, defaultName string) (name string, numFmt string, err error) {
	if tag == "" {
		return strings.ToLower(defaultName), "", nil
	}
	parts := strings.Split(tag, ",")
	name = parts[0]
	if name == "" {
		name = strings.ToLower(defaultName)
	}
	if len(parts) > 1 && strings.HasPrefix(parts[1], "numfmt:") {
		numFmt = strings.TrimPrefix(parts[1], "numfmt:")
	}
	return name, numFmt, nil
}
