package main

import (
	"archive/zip"
	"fmt"
	"io"
	"os"
	"regexp"
	"strings"
	"syscall"
	"unsafe"
)

func main() {
	// Проверяем, передан ли аргумент с путём к файлу
	if len(os.Args) < 2 {
		// Нет аргумента — просто выходим
		return
	}

	// Берём путь к файлу из первого аргумента
	filePath := os.Args[1]

	// Извлекаем текст из DOCX
	text, err := extractTextFromDOCX(filePath)
	if err != nil {
		return
	}

	// Кладём в буфер обмена
	_ = setClipboard(text)
}

func extractTextFromDOCX(filePath string) (string, error) {
	r, err := zip.OpenReader(filePath)
	if err != nil {
		return "", fmt.Errorf("не удалось открыть DOCX: %v", err)
	}
	defer r.Close()

	var docXML []byte
	for _, f := range r.File {
		if f.Name == "word/document.xml" {
			rc, err := f.Open()
			if err != nil {
				return "", err
			}
			docXML, err = io.ReadAll(rc)
			rc.Close()
			if err != nil {
				return "", err
			}
			break
		}
	}

	if docXML == nil {
		return "", fmt.Errorf("word/document.xml не найден")
	}

	text := extractTextWithParagraphs(docXML)
	if len(text) == 0 {
		return "", fmt.Errorf("не удалось извлечь текст")
	}

	return text, nil
}

func extractTextWithParagraphs(xmlData []byte) string {
	content := string(xmlData)

	type textPiece struct {
		text      string
		startPos  int
		paragraph int
	}

	reParagraphEnd := regexp.MustCompile(`</w:p>`)
	paragraphEnds := reParagraphEnd.FindAllStringIndex(content, -1)

	reText := regexp.MustCompile(`<w:t[^>]*>([^<]*)</w:t>`)
	matches := reText.FindAllStringSubmatchIndex(content, -1)

	if len(matches) == 0 {
		return ""
	}

	var pieces []textPiece
	for _, match := range matches {
		if len(match) < 4 {
			continue
		}
		textContent := content[match[2]:match[3]]
		startPos := match[0]

		piece := textPiece{
			text:     textContent,
			startPos: startPos,
		}

		piece.paragraph = -1
		for i, end := range paragraphEnds {
			if startPos < end[1] {
				piece.paragraph = i
				break
			}
		}

		pieces = append(pieces, piece)
	}

	var result strings.Builder
	currentParagraph := -1
	var paragraphText strings.Builder

	for _, piece := range pieces {
		if piece.paragraph != currentParagraph {
			if currentParagraph != -1 {
				result.WriteString(strings.TrimSpace(paragraphText.String()))
				result.WriteString("\r\n\r\n")
				paragraphText.Reset()
			}
			currentParagraph = piece.paragraph
		}
		paragraphText.WriteString(piece.text)
	}

	if paragraphText.Len() > 0 {
		result.WriteString(strings.TrimSpace(paragraphText.String()))
	}

	finalText := result.String()

	reMultipleNewlines := regexp.MustCompile(`\r\n\r\n\r\n+`)
	finalText = reMultipleNewlines.ReplaceAllString(finalText, "\r\n\r\n")

	rePunctuation := regexp.MustCompile(`\s+([.,!?;:])`)
	finalText = rePunctuation.ReplaceAllString(finalText, "$1")

	return strings.TrimSpace(finalText)
}

func setClipboard(text string) error {
	user32 := syscall.NewLazyDLL("user32")
	kernel32 := syscall.NewLazyDLL("kernel32")

	openClipboard := user32.NewProc("OpenClipboard")
	r1, _, err := openClipboard.Call(0)
	if r1 == 0 {
		return fmt.Errorf("OpenClipboard failed: %v", err)
	}
	defer func() {
		closeClipboard := user32.NewProc("CloseClipboard")
		closeClipboard.Call()
	}()

	emptyClipboard := user32.NewProc("EmptyClipboard")
	emptyClipboard.Call()

	utf16, err := syscall.UTF16FromString(text)
	if err != nil {
		return err
	}

	globalAlloc := kernel32.NewProc("GlobalAlloc")
	hMem, _, _ := globalAlloc.Call(0x0042, uintptr(len(utf16)*2))
	if hMem == 0 {
		return fmt.Errorf("GlobalAlloc failed")
	}

	globalLock := kernel32.NewProc("GlobalLock")
	ptr, _, _ := globalLock.Call(hMem)
	if ptr == 0 {
		return fmt.Errorf("GlobalLock failed")
	}
	defer func() {
		globalUnlock := kernel32.NewProc("GlobalUnlock")
		globalUnlock.Call(hMem)
	}()

	for i, ch := range utf16 {
		*(*uint16)(unsafe.Pointer(ptr + uintptr(i*2))) = ch
	}

	setClipboardData := user32.NewProc("SetClipboardData")
	r2, _, err := setClipboardData.Call(13, hMem)
	if r2 == 0 {
		return fmt.Errorf("SetClipboardData failed: %v", err)
	}

	return nil
}
