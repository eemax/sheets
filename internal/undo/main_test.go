package undo

import (
	"os"
	"testing"

	"github.com/eemax/sheets/internal/xlsxtest"
)

func TestMain(m *testing.M) { os.Exit(xlsxtest.OwnCache(m.Run)) }
