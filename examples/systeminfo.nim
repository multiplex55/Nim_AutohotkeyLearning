import nimahk/systeminfo

let info = readSystemInfo()
echo "Process architecture: ", info.processArchitecture
echo "Native architecture: ", info.nativeArchitecture
echo "Logical processors: ", info.logicalProcessorCount
echo "Total physical memory (bytes): ", info.totalPhysicalBytes
echo "Available physical memory (bytes): ", info.availablePhysicalBytes
