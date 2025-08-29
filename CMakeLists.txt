
cmake_minimum_required(VERSION 3.31)

add_compile_options("$<$<CXX_COMPILER_ID:MSVC>:/utf-8>")

set(APPNAME "WPSDemo")
set(CMAKE_INCLUDE_CURRENT_DIR ON)
set(CMAKE_CXX_STANDARD 17)
set(CMAKE_CXX_STANDARD_REQUIRED ON)

project(${APPNAME} LANGUAGES CXX)

set(SRC
        ./src/Main.cpp
        ./src/ControlWPS.cpp
)

add_executable(${APPNAME}
    ${SRC}
)
