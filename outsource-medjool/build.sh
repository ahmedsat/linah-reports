
GOOS=windows GOARCH=amd64 CGO_ENABLED=0 go build -v -o ./grades/outsource-grades.exe ./grades

GOOS=windows GOARCH=amd64 CGO_ENABLED=0 go build -v -o ./sizes/outsource-sizes.exe ./sizes
